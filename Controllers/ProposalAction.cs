using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Mvc;
using Proposal_Form.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Proposal_Form.Controllers
{
    public class ProposalController : Controller
    {
        private readonly string _templatePath;

        public ProposalController(IWebHostEnvironment env)
        {
            string relativePath = Path.Combine(env.ContentRootPath, "wordfile", "TechProposalThermal_ProjectsOLD.docx");
            string parentPath = Path.Combine(Directory.GetParent(env.ContentRootPath)?.FullName ?? env.ContentRootPath, "wordfile", "TechProposalThermal_ProjectsOLD.docx");
            string exePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "wordfile", "TechProposalThermal_ProjectsOLD.docx");

            if (System.IO.File.Exists(relativePath)) _templatePath = relativePath;
            else if (System.IO.File.Exists(parentPath)) _templatePath = parentPath;
            else if (System.IO.File.Exists(exePath)) _templatePath = exePath;
            else _templatePath = relativePath;
        }

        // ══════════════════════════════════════════════════════════════════════
        // GET /Proposal/Create
        // ══════════════════════════════════════════════════════════════════════
        [HttpGet]
        public IActionResult Create()
        {
            var model = new ProposalValue();

            if (!System.IO.File.Exists(_templatePath))
            {
                ViewBag.TemplateError = $"Template not found at: {_templatePath}";
                return View(model);
            }

            using var wordDoc = WordprocessingDocument.Open(_templatePath, false);
            var body = wordDoc.MainDocumentPart.Document.Body;
            int totalParas = body.Descendants<Paragraph>().Count();

            string currentSection = null;
            string currentCategory = null;

            foreach (var el in body.Elements())
            {
                if (el is not Paragraph para) continue;
                string text = para.InnerText.Trim();
                bool isBreak = para.Descendants<Break>().Any(b => b.Type?.Value == BreakValues.Page);
                if (string.IsNullOrWhiteSpace(text) || isBreak) continue;

                string lower = text.ToLower();
                string styleId = GetStyleId(para);

                if (styleId == "1Heading" && lower == "considerations") { currentSection = "CONSIDERATIONS"; currentCategory = null; continue; }
                if (styleId == "1Heading" && lower == "exclusions") { currentSection = "EXCLUSIONS"; currentCategory = null; continue; }
                if (styleId == "1Heading" && lower == "softwares") break;

                if (currentSection == "CONSIDERATIONS")
                {
                    if (styleId == "2SubHeading")
                    {
                        currentCategory = text;
                        if (!model.CategorySelections.ContainsKey(currentCategory))
                            model.CategorySelections[currentCategory] = "Yes";
                        continue;
                    }
                    model.Considerations.Add(new ProposalValue.ItemSelection
                    { Text = text, Selected = "Yes", Category = currentCategory, Style = styleId });
                }
                else if (currentSection == "EXCLUSIONS")
                {
                    model.Exclusions.Add(new ProposalValue.ItemSelection
                    { Text = text, Selected = "Yes", Style = styleId });
                }
            }

            bool pastSw = false;
            int srNo = 1;
            foreach (var el in body.Elements())
            {
                if (el is Paragraph hp && GetStyleId(hp) == "1Heading" && hp.InnerText.Trim().ToLower() == "softwares")
                { pastSw = true; continue; }

                if (pastSw && el is Table swTable)
                {
                    foreach (var row in swTable.Elements<TableRow>().Skip(1))
                    {
                        var cells = row.Elements<TableCell>().ToList();
                        if (cells.Count >= 3)
                            model.Softwares.Add(new ProposalValue.SoftwareItem
                            { SrNo = srNo++.ToString(), Particular = cells[1].InnerText.Trim(), Software = cells[2].InnerText.Trim() });
                    }
                    break;
                }
            }

            ViewBag.DebugInfo = $"Path: {_templatePath} | Paras: {totalParas} | Cons: {model.Considerations.Count} | Excl: {model.Exclusions.Count} | SW: {model.Softwares.Count}";
            return View(model);
        }

        // ══════════════════════════════════════════════════════════════════════
        // POST /Proposal/GenerateProposal
        // ══════════════════════════════════════════════════════════════════════
        [HttpPost]
        [ValidateAntiForgeryToken]
        public IActionResult GenerateProposal(ProposalValue model)
        {
            if (string.IsNullOrWhiteSpace(model.ClientName) ||
                string.IsNullOrWhiteSpace(model.ConsultantName) ||
                string.IsNullOrWhiteSpace(model.Location) ||
                model.Date == null)
            {
                ModelState.AddModelError("FormError", "Please fill all required Details before generating the proposal.");
                return View("Create", model);
            }

            string outputName = $"Thermal_proposal_{model.ClientName.Replace(" ", "_")}.docx";
            string outputPath = Path.Combine(Path.GetTempPath(), outputName);
            string templatePath = Path.Combine(Directory.GetCurrentDirectory(), "wordfile", "TechProposalThermal_ProjectsOLD.docx");

            System.IO.File.Copy(templatePath, outputPath, true);

            using (var wordDoc = WordprocessingDocument.Open(outputPath, true))
            {
                var body = wordDoc.MainDocumentPart.Document.Body;

                Paragraph templateListPara = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => GetStyleId(p) == "ListParagraph");

                // STEP 1: Replace all placeholders (XYZ, XX, LOC, DD.MM.YYYY)
                ReplacePlaceholders(wordDoc,
                    model.ClientName,
                    model.ConsultantName,
                    model.Location,
                    model.Date?.ToString("dd.MM.yyyy") ?? "");

                // STEP 2: Fix subtitle line "M/s CLIENT, CAP MW – CLIENT"
                //         Last CLIENT should be LOCATION (State)
                FixThermalSubtitleLine(body, model.ClientName, model.Location);

                // ══════════════════════════════════════════════════════════════
                // CONSIDERATIONS
                // ══════════════════════════════════════════════════════════════
                RemoveSectionBody(body, "considerations", "exclusions");

                var selCons = model.Considerations
                    .Where(x =>
                    {
                        if (!string.IsNullOrWhiteSpace(x.Category) &&
                            model.CategorySelections != null &&
                            model.CategorySelections.TryGetValue(x.Category, out var cv) && cv == "No")
                            return false;
                        return x.Selected == "Yes";
                    }).ToList();

                var extraConsLines = string.IsNullOrWhiteSpace(model.ExtraConsiderations)
                    ? new List<string>()
                    : model.ExtraConsiderations
                        .Split('\n')
                        .Select(s => s.Trim())
                        .Where(s => !string.IsNullOrWhiteSpace(s))
                        .ToList();

                bool hasAnyCons = selCons.Any() || extraConsLines.Any();

                if (!hasAnyCons)
                {
                    FindHeading(body, "considerations")?.Remove();
                }
                else
                {
                    var consHead = FindHeading(body, "considerations");
                    if (consHead != null)
                    {
                        // Extra lines — plain style, NO auto-numbering
                        foreach (var line in Enumerable.Reverse(extraConsLines))
                            consHead.InsertAfterSelf(MakePlainParagraph(line));

                        var grouped = selCons.GroupBy(x => x.Category ?? string.Empty).ToList();
                        foreach (var grp in Enumerable.Reverse(grouped))
                        {
                            foreach (var item in Enumerable.Reverse(grp.ToList()))
                            {
                                Paragraph p = item.Style == "ListParagraph"
                                    ? CloneListParagraph(templateListPara, item.Text)
                                    : MakeBodyNumberedParagraph(item.Text);
                                consHead.InsertAfterSelf(p);
                            }
                            if (!string.IsNullOrWhiteSpace(grp.Key))
                                consHead.InsertAfterSelf(MakeSubHeadingParagraph(grp.Key));
                        }
                    }
                }

                // ══════════════════════════════════════════════════════════════
                // EXCLUSIONS
                // ══════════════════════════════════════════════════════════════
                RemoveSectionBody(body, "exclusions", "softwares");

                var selExcl = model.Exclusions.Where(x => x.Selected == "Yes").ToList();

                var extraExclLines = string.IsNullOrWhiteSpace(model.ExtraExclusions)
                    ? new List<string>()
                    : model.ExtraExclusions
                        .Split('\n')
                        .Select(s => s.Trim())
                        .Where(s => !string.IsNullOrWhiteSpace(s))
                        .ToList();

                bool hasAnyExcl = selExcl.Any() || extraExclLines.Any();

                if (!hasAnyExcl)
                {
                    FindHeading(body, "exclusions")?.Remove();
                }
                else
                {
                    var exclHead = FindHeading(body, "exclusions");
                    if (exclHead != null)
                    {
                        // Add spacing before EXCLUSIONS heading
                        AddSpacingBeforeHeading(exclHead);
                        foreach (var line in Enumerable.Reverse(extraExclLines))
                            exclHead.InsertAfterSelf(MakePlainParagraph(line));
                        for (int i = selExcl.Count - 1; i >= 0; i--)
                            exclHead.InsertAfterSelf(MakeExclusionParagraph(selExcl[i].Text));
                    }
                }

                // ══════════════════════════════════════════════════════════════
                // SOFTWARES
                // ══════════════════════════════════════════════════════════════
                var selSw = model.Softwares.Where(x => x.Selected == "Yes").ToList();
                if (!selSw.Any())
                    RemoveSoftwaresSectionCompletely(body);
                else
                {
                    var swHead = FindHeading(body, "softwares");
                    if (swHead != null) AddSpacingBeforeHeading(swHead);
                    ReplaceSoftwareTable(body, selSw);
                }

                wordDoc.MainDocumentPart.Document.Save();
            }

            return File(
                System.IO.File.ReadAllBytes(outputPath),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                outputName);
        }

        // ══════════════════════════════════════════════════════════════════════
        // Replace placeholders in body + headers + footers
        // Thermal placeholders: XYZ=Client, XX=Capacity, LOC=State, DD.MM.YYYY=Date
        // Special: subtitle "M/s XYZ, XX MW – XYZ" last XYZ = State NOT client
        // ══════════════════════════════════════════════════════════════════════
        private void ReplacePlaceholders(WordprocessingDocument wordDoc,
            string client, string capacity, string location, string date)
        {
            var mainPart = wordDoc.MainDocumentPart;

            // STEP A: Fix subtitle paragraph BEFORE XYZ global replacement
            // Subtitle pattern: "M/s XYZ, XX MW – XYZ" or "M/s XYZ, XX MW - XYZ"
            // We replace it specially so last XYZ becomes location not client
            FixSubtitleBeforeReplacement(mainPart.Document.Body, client, capacity, location);

            // STEP B: Normal replacement on all text nodes
            PatchTextNodes(mainPart.Document.Body.Descendants<Text>().ToList(),
                           client, capacity, location, date);

            foreach (var hp in mainPart.HeaderParts)
            {
                FixSubtitleBeforeReplacement(hp.Header, client, capacity, location);
                PatchTextNodes(hp.Header.Descendants<Text>().ToList(), client, capacity, location, date);
                hp.Header.Save();
            }

            foreach (var fp in mainPart.FooterParts)
            {
                PatchTextNodes(fp.Footer.Descendants<Text>().ToList(), client, capacity, location, date);
                fp.Footer.Save();
            }
        }

        // Fix subtitle line BEFORE global XYZ replacement
        // Finds "M/s XYZ, XX MW – XYZ" and replaces with "M/s CLIENT, CAP MW – LOCATION"
        private void FixSubtitleBeforeReplacement(OpenXmlElement root, string client, string capacity, string location)
        {
            foreach (var para in root.Descendants<Paragraph>())
            {
                var allText = para.Descendants<Text>().ToList();
                if (allText.Count == 0) continue;

                string full = string.Join("", allText.Select(t => t.Text));

                // Check if this paragraph has the subtitle pattern
                // Pattern: contains "XYZ" AND "MW" AND ("–" or "-") AND ends with "XYZ" or "XYZ."
                if (!full.Contains("XYZ") || !full.Contains("MW")) continue;
                if (!full.Contains("\u2013") && !full.Contains("\u2014") && !full.Contains(" - ")) continue;

                // Must have at least 2 XYZ occurrences (one = client, one = state)
                int xyzCount = Regex.Matches(full, "XYZ").Count;
                if (xyzCount < 2) continue;

                // This is the subtitle line - replace carefully
                // Replace: "M/s XYZ" → "M/s CLIENT" (first occurrence)
                // Replace: "XX" → capacity
                // Replace: "– XYZ" or "- XYZ" → "– LOCATION"
                string newText = full;
                // Replace XX (capacity) first
                newText = Regex.Replace(newText, @"(?<![A-Za-z])XX(?![A-Za-z])", capacity);
                // Replace last "XYZ" with location (en-dash, em-dash, or hyphen variant)
                newText = Regex.Replace(newText, @"(\u2013\s*|–\s*|-\s*)XYZ(\.?)$",
                    m => m.Groups[1].Value + location + m.Groups[2].Value);
                // Replace remaining XYZ with client
                newText = newText.Replace("XYZ", client);

                // Put result in first text node, blank rest
                allText[0].Text = newText;
                allText[0].Space = SpaceProcessingModeValues.Preserve;
                for (int i = 1; i < allText.Count; i++) allText[i].Text = "";
            }
        }

        private void PatchTextNodes(List<Text> texts,
            string client, string capacity, string location, string date)
        {
            // 1. Date
            foreach (var t in texts)
                if (t.Text.Contains("DD.MM.YYYY"))
                    t.Text = t.Text.Replace("DD.MM.YYYY", date);

            // 2. Capacity — standalone XX only
            foreach (var t in texts)
                if (Regex.IsMatch(t.Text, @"(?<![A-Za-z])XX(?![A-Za-z])"))
                    t.Text = Regex.Replace(t.Text, @"(?<![A-Za-z])XX(?![A-Za-z])", capacity);

            // 3. LOC → State
            foreach (var t in texts)
                if (t.Text.Contains("LOC"))
                    t.Text = t.Text.Replace("LOC", location);

            // 4. XYZ → Client (ALL occurrences)
            foreach (var t in texts)
                if (t.Text.Contains("XYZ"))
                    t.Text = t.Text.Replace("XYZ", client);
        }

        // ══════════════════════════════════════════════════════════════════════
        // FIX: Subtitle line "M/s CLIENT, CAP MW – CLIENT" last CLIENT = LOCATION
        // Called AFTER ReplacePlaceholders as a safety fallback
        // ══════════════════════════════════════════════════════════════════════
        private void FixThermalSubtitleLine(Body body, string client, string location)
        {
            if (string.IsNullOrWhiteSpace(client) || client == location) return;

            string[] wrongSuffixes = { $"MW \u2013 {client}", $"MW - {client}", $"MW \u2014 {client}" };
            string[] correctSuffixes = { $"MW \u2013 {location}", $"MW - {location}", $"MW \u2014 {location}" };

            foreach (var para in body.Descendants<Paragraph>())
            {
                var allText = para.Descendants<Text>().ToList();
                if (allText.Count == 0) continue;

                string full = string.Join("", allText.Select(t => t.Text));

                for (int i = 0; i < wrongSuffixes.Length; i++)
                {
                    if (!full.Contains(wrongSuffixes[i])) continue;
                    string newText = full.Replace(wrongSuffixes[i], correctSuffixes[i]);
                    allText[0].Text = newText;
                    allText[0].Space = SpaceProcessingModeValues.Preserve;
                    for (int j = 1; j < allText.Count; j++) allText[j].Text = "";
                    break;
                }
            }
        }

        // ══════════════════════════════════════════════════════════════════════
        // Clone real ListParagraph for proper bullet alignment
        // ══════════════════════════════════════════════════════════════════════
        private Paragraph CloneListParagraph(Paragraph templatePara, string text)
        {
            if (templatePara == null)
            {
                return new Paragraph(
                    new ParagraphProperties(
                        new ParagraphStyleId { Val = "ListParagraph" },
                        new Indentation { Left = "720", Hanging = "360" }),
                    new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));
            }

            var cloned = (Paragraph)templatePara.CloneNode(true);
            foreach (var run in cloned.Elements<Run>().ToList()) run.Remove();

            var templateRun = templatePara.Elements<Run>().FirstOrDefault();
            Run newRun;
            if (templateRun != null)
            {
                newRun = (Run)templateRun.CloneNode(true);
                foreach (var t in newRun.Elements<Text>().ToList()) t.Remove();
                newRun.Append(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            }
            else
            {
                newRun = new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            }
            cloned.Append(newRun);
            return cloned;
        }

        // ══════════════════════════════════════════════════════════════════════
        // Document helpers
        // ══════════════════════════════════════════════════════════════════════
        private void RemoveSoftwaresSectionCompletely(Body body)
        {
            bool past = false;
            var toRemove = new List<OpenXmlElement>();
            foreach (var el in body.Elements())
            {
                if (!past)
                {
                    if (el is Paragraph hp && GetStyleId(hp) == "1Heading" && hp.InnerText.Trim().ToLower() == "softwares")
                    { toRemove.Add(el); past = true; }
                    continue;
                }
                if (el is Table) { toRemove.Add(el); break; }
                else if (el is Paragraph p && string.IsNullOrWhiteSpace(p.InnerText)) toRemove.Add(el);
                else break;
            }
            foreach (var e in toRemove) e.Remove();
        }

        private Paragraph FindHeading(Body body, string lowerKw) =>
            body.Descendants<Paragraph>()
                .FirstOrDefault(p => GetStyleId(p) == "1Heading" && p.InnerText.Trim().ToLower() == lowerKw);

        private void RemoveSectionBody(Body body, string startKw, string stopKw)
        {
            bool removing = false;
            var toRemove = new List<OpenXmlElement>();
            foreach (var el in body.Elements())
            {
                if (el is not Paragraph p) continue;
                string lower = p.InnerText.Trim().ToLower();
                bool isH1 = GetStyleId(p) == "1Heading";
                if (!removing && isH1 && lower == startKw) { removing = true; continue; }
                if (removing && isH1 && lower == stopKw) { removing = false; break; }
                if (removing) toRemove.Add(p);
            }
            foreach (var e in toRemove) e.Remove();
        }

        private void ReplaceSoftwareTable(Body body, List<ProposalValue.SoftwareItem> items)
        {
            bool past = false;
            foreach (var el in body.Elements())
            {
                if (el is Paragraph hp && GetStyleId(hp) == "1Heading" && hp.InnerText.Trim().ToLower() == "softwares")
                { past = true; continue; }

                if (past && el is Table tbl)
                {
                    var rows = tbl.Elements<TableRow>().ToList();
                    if (rows.Count < 1) break;
                    var templateDataRow = rows.Count > 1 ? (TableRow)rows[1].CloneNode(true) : null;
                    foreach (var r in rows.Skip(1).ToList()) r.Remove();

                    int sr = 1;
                    foreach (var item in items)
                    {
                        TableRow newRow;
                        if (templateDataRow != null)
                        {
                            newRow = (TableRow)templateDataRow.CloneNode(true);
                            var cells = newRow.Elements<TableCell>().ToList();
                            if (cells.Count > 0) SetCellTextRemoveNum(cells[0], sr + ".");
                            if (cells.Count > 1) SetCellText(cells[1], item.Particular ?? "");
                            if (cells.Count > 2) SetCellText(cells[2], item.Software ?? "");
                        }
                        else
                        {
                            newRow = new TableRow(
                                MakeCell(sr + "."),
                                MakeCell(item.Particular ?? ""),
                                MakeCell(item.Software ?? ""));
                        }
                        tbl.Append(newRow);
                        sr++;
                    }
                    break;
                }
            }
        }

        private void SetCellText(TableCell cell, string text)
        {
            var para = cell.Elements<Paragraph>().FirstOrDefault();
            if (para == null) return;
            foreach (var run in para.Elements<Run>().ToList()) run.Remove();
            para.Append(new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));
        }

        private void SetCellTextRemoveNum(TableCell cell, string text)
        {
            var para = cell.Elements<Paragraph>().FirstOrDefault();
            if (para == null) return;
            var pPr = para.Elements<ParagraphProperties>().FirstOrDefault();
            if (pPr == null) { pPr = new ParagraphProperties(); para.PrependChild(pPr); }
            pPr.GetFirstChild<NumberingProperties>()?.Remove();
            pPr.Append(new NumberingProperties(new NumberingId { Val = 0 }));
            foreach (var run in para.Elements<Run>().ToList()) run.Remove();
            para.Append(new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));
        }

        private Paragraph MakeBodyNumberedParagraph(string text) =>
            new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "3BodyNumbered" }),
                new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));

        // Plain paragraph — NO auto-numbering (for extra job-specific lines)
        private Paragraph MakePlainParagraph(string text) =>
            new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "3BodyNumbered" },
                    new NumberingProperties(new NumberingId { Val = 0 })),
                new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));

        private Paragraph MakeSubHeadingParagraph(string text) =>
            new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "2SubHeading" },
                    new ParagraphMarkRunProperties(new Underline { Val = UnderlineValues.Single })),
                new Run(
                    new RunProperties(new Underline { Val = UnderlineValues.Single }),
                    new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));

        private Paragraph MakeExclusionParagraph(string text) =>
            new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "2SubHeading" }),
                new Run(
                    new RunProperties(new Bold { Val = new OnOffValue(false) }),
                    new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));

        private TableCell MakeCell(string text, bool bold = false)
        {
            var run = new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            if (bold) run.PrependChild(new RunProperties(new Bold()));
            return new TableCell(
                new TableCellProperties(new TableCellWidth { Type = TableWidthUnitValues.Auto }),
                new Paragraph(run));
        }

        // Add empty spacing paragraph before heading to match template layout
        private void AddSpacingBeforeHeading(Paragraph heading)
        {
            var emptyPara = new Paragraph(
                new ParagraphProperties(
                    new SpacingBetweenLines
                    {
                        Before = "0",
                        After = "0",
                        Line = "240",
                        LineRule = LineSpacingRuleValues.Auto
                    }));
            heading.InsertBeforeSelf(emptyPara);
        }

        private string GetStyleId(Paragraph para) =>
            para.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? string.Empty;
    }
}