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
    public class TechProposalsController : Controller
    {
        private readonly string _templatePath;

        public TechProposalsController(IWebHostEnvironment env)
        {
            // RE Projects template
            string relativePath = Path.Combine(env.ContentRootPath, "wordfile", "Technical_ProposalRE_Projects.docx");
            string parentPath = Path.Combine(Directory.GetParent(env.ContentRootPath)?.FullName ?? env.ContentRootPath, "wordfile", "Technical_ProposalRE_Projects.docx");
            string exePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "wordfile", "Technical_ProposalRE_Projects.docx");

            if (System.IO.File.Exists(relativePath)) _templatePath = relativePath;
            else if (System.IO.File.Exists(parentPath)) _templatePath = parentPath;
            else if (System.IO.File.Exists(exePath)) _templatePath = exePath;
            else _templatePath = relativePath;
        }

        // ══════════════════════════════════════════════════════════════════════
        // GET  /TechProposals/Create
        // ══════════════════════════════════════════════════════════════════════
        [HttpGet]
        public IActionResult Create()
        {
            var model = new TechProposal();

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
                    model.Considerations.Add(new TechProposal.ItemSelection
                    { Text = text, Selected = "Yes", Category = currentCategory, Style = styleId });
                }
                else if (currentSection == "EXCLUSIONS")
                {
                    model.Exclusions.Add(new TechProposal.ItemSelection
                    { Text = text, Selected = "Yes", Style = styleId });
                }
            }

            bool pastSw = false; int srNo = 1;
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
                            model.Softwares.Add(new TechProposal.SoftwareItem
                            { SrNo = srNo++.ToString(), Particular = cells[1].InnerText.Trim(), Software = cells[2].InnerText.Trim() });
                    }
                    break;
                }
            }

            ViewBag.DebugInfo = $"Path: {_templatePath} | Paras: {totalParas} | Cons: {model.Considerations.Count} | Excl: {model.Exclusions.Count} | SW: {model.Softwares.Count}";
            return View(model);
        }

        // ══════════════════════════════════════════════════════════════════════
        // POST /TechProposals/GenerateProposal
        // ══════════════════════════════════════════════════════════════════════
        [HttpPost]
        [ValidateAntiForgeryToken]
        public IActionResult GenerateProposal(TechProposal model)
        {
            if (string.IsNullOrWhiteSpace(model.ClientName) ||
                string.IsNullOrWhiteSpace(model.ProjectCapacity) ||
                string.IsNullOrWhiteSpace(model.ProjectType) ||
                string.IsNullOrWhiteSpace(model.State) ||
                model.EnquiryDate == null)
            {
                ModelState.AddModelError("FormError", "Please fill all required Details before generating the proposal.");
                return View("Create", model);
            }

            string outputName = $"RE_proposal_{model.ClientName.Replace(" ", "_")}.docx";
            string outputPath = Path.Combine(Path.GetTempPath(), outputName);
            System.IO.File.Copy(_templatePath, outputPath, overwrite: true);

            using (var wordDoc = WordprocessingDocument.Open(outputPath, true))
            {
                var body = wordDoc.MainDocumentPart.Document.Body;

                Paragraph templateListPara = body.Descendants<Paragraph>()
                    .FirstOrDefault(p => GetStyleId(p) == "ListParagraph");

                // STEP 1: Replace simple placeholders
                ReplacePlaceholders(wordDoc,
                    model.ClientName,
                    model.ProjectCapacity,
                    model.ProjectType,
                    model.State,
                    model.EnquiryDate.Value.ToString("dd.MM.yyyy"));

                // STEP 2: Fix split-node ProjectType (Solar/Wind/BESS/Hybrid across XML nodes)
                MergeAndReplaceProjectType(body, model.ProjectType);
                foreach (var hp in wordDoc.MainDocumentPart.HeaderParts)
                    MergeAndReplaceProjectType(hp.Header, model.ProjectType);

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

                var extraLines = string.IsNullOrWhiteSpace(model.ExtraConsiderations)
                    ? new List<string>()
                    : model.ExtraConsiderations
                        .Split('\n')
                        .Select(s => s.Trim())
                        .Where(s => !string.IsNullOrWhiteSpace(s))
                        .ToList();

                bool hasAnyCons = selCons.Any() || extraLines.Any();

                if (!hasAnyCons)
                {
                    FindHeading(body, "considerations")?.Remove();
                }
                else
                {
                    var consHead = FindHeading(body, "considerations");
                    if (consHead != null)
                    {
                        foreach (var line in Enumerable.Reverse(extraLines))
                            consHead.InsertAfterSelf(MakeBodyNumberedParagraph(line));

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
                if (!selExcl.Any())
                    FindHeading(body, "exclusions")?.Remove();
                else
                {
                    var exclHead = FindHeading(body, "exclusions");
                    if (exclHead != null)
                    {
                        // Add spacing before EXCLUSIONS heading
                        AddSpacingBeforeHeading(exclHead);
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
                    // Add 3 spacing paragraphs before SOFTWARES heading (matches template)
                    var swHead = FindHeading(body, "softwares");
                    if (swHead != null)
                    {
                        AddSpacingBeforeHeading(swHead);
                        AddSpacingBeforeHeading(swHead);
                        AddSpacingBeforeHeading(swHead);
                    }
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
        // RE template placeholders:
        //   XYZ                    → ClientName  (ALL occurrences)
        //   XX                     → Capacity MW (standalone)
        //   ABC                    → State
        //   Solar/Wind/BESS/Hybrid → ProjectType (may be split across XML nodes)
        //   DD.MM.YYYY             → Date
        // ══════════════════════════════════════════════════════════════════════
        private void ReplacePlaceholders(WordprocessingDocument wordDoc,
            string client, string capacity, string projectType, string state, string date)
        {
            var mainPart = wordDoc.MainDocumentPart;

            PatchTextNodes(mainPart.Document.Body.Descendants<Text>().ToList(),
                           client, capacity, projectType, state, date);

            foreach (var hp in mainPart.HeaderParts)
            {
                PatchTextNodes(hp.Header.Descendants<Text>().ToList(),
                               client, capacity, projectType, state, date);
                hp.Header.Save();
            }

            foreach (var fp in mainPart.FooterParts)
            {
                PatchTextNodes(fp.Footer.Descendants<Text>().ToList(),
                               client, capacity, projectType, state, date);
                fp.Footer.Save();
            }
        }

        private void PatchTextNodes(List<Text> texts,
            string client, string capacity, string projectType, string state, string date)
        {
            // 1. Date
            foreach (var t in texts)
                if (t.Text.Contains("DD.MM.YYYY"))
                    t.Text = t.Text.Replace("DD.MM.YYYY", date);

            // 2. Capacity — standalone XX only
            foreach (var t in texts)
                if (Regex.IsMatch(t.Text, @"(?<![A-Za-z])XX(?![A-Za-z])"))
                    t.Text = Regex.Replace(t.Text, @"(?<![A-Za-z])XX(?![A-Za-z])", capacity);

            // 3. ProjectType — DO NOT replace partial fragments here
            //    MergeAndReplaceProjectType() handles ALL cases paragraph-level
            //    Only replace if the FULL placeholder is in a single node
            foreach (var t in texts)
                if (t.Text == "Solar/Wind/BESS/Hybrid")
                    t.Text = projectType;

            // 4. ABC → State
            foreach (var t in texts)
                if (t.Text.Contains("ABC"))
                    t.Text = t.Text.Replace("ABC", state);

            // 5. XYZ → Client
            foreach (var t in texts)
                if (t.Text.Contains("XYZ"))
                    t.Text = t.Text.Replace("XYZ", client);
        }

        // ══════════════════════════════════════════════════════════════════════
        // FIX: "Solar/Wind/BESS/Hybrid" split across XML runs.
        // ONLY blanks the fragment runs that are part of the split pattern.
        // Does NOT touch other runs (preserves XYZ, XX, ABC highlights).
        // ══════════════════════════════════════════════════════════════════════
        private void MergeAndReplaceProjectType(OpenXmlElement root, string projectType)
        {
            var patterns = new[] { "Solar/Wind/BESS/Hybrid", "Solar/Wind/BESS/", "Solar/Wind/" };

            foreach (var para in root.Descendants<Paragraph>())
            {
                var allTextNodes = para.Descendants<Text>().ToList();
                if (allTextNodes.Count == 0) continue;

                string fullText = string.Join("", allTextNodes.Select(t => t.Text));

                string matched = patterns.FirstOrDefault(p => fullText.Contains(p));
                if (matched == null) continue;
                if (!fullText.Contains("Solar/Wind")) continue;

                // Find the FIRST text node that contains start of pattern
                // Walk through nodes finding where "Solar/Wind" starts
                int patternStartNode = -1;
                int patternEndNode = -1;
                string builtSoFar = "";

                for (int i = 0; i < allTextNodes.Count; i++)
                {
                    string nodeText = allTextNodes[i].Text;

                    // Check if this node starts the pattern
                    if (patternStartNode < 0)
                    {
                        // Check if "Solar" or partial match starts here
                        string testBuild = builtSoFar + nodeText;
                        // Does the pattern start within this node or does adding this node
                        // make a partial pattern possible?
                        if (nodeText.Contains("Solar/Wind") ||
                            (builtSoFar.Length == 0 && nodeText.Contains("Solar/")))
                        {
                            patternStartNode = i;
                        }
                        else if (nodeText.Contains("Solar"))
                        {
                            // "Solar" is here, pattern might span next node
                            patternStartNode = i;
                        }
                        builtSoFar = testBuild;
                    }
                    else
                    {
                        builtSoFar += nodeText;
                    }

                    // Check if we've accumulated enough to contain the full pattern
                    if (patternStartNode >= 0 && builtSoFar.Contains(matched))
                    {
                        patternEndNode = i;
                        break;
                    }
                }

                if (patternStartNode < 0 || patternEndNode < 0)
                {
                    // Fallback: find nodes that contain Solar/Wind fragments and fix them
                    for (int i = 0; i < allTextNodes.Count; i++)
                    {
                        if (allTextNodes[i].Text.Contains("Solar/Wind/BESS/Hybrid"))
                        { allTextNodes[i].Text = projectType; break; }
                        else if (allTextNodes[i].Text.Contains("Solar/Wind/BESS/"))
                        { allTextNodes[i].Text = projectType; break; }
                        else if (allTextNodes[i].Text.Contains("Solar/Wind/"))
                        { allTextNodes[i].Text = projectType; break; }
                    }
                    continue;
                }

                // Build the replacement:
                // - Text BEFORE the pattern in patternStartNode: keep as-is (it's in same node)
                // - The pattern itself: replace with projectType
                // - Text AFTER the pattern in patternEndNode: keep as-is
                string startNodeText = allTextNodes[patternStartNode].Text;
                int patternPosInStart = startNodeText.IndexOf("Solar");
                if (patternPosInStart < 0) patternPosInStart = 0;

                // Get text before pattern start in startNode
                string beforePattern = patternPosInStart > 0
                    ? startNodeText.Substring(0, patternPosInStart)
                    : "";

                // Get text after pattern end in endNode
                string endNodeText = allTextNodes[patternEndNode].Text;
                string accumulatedPattern = "";
                for (int i = patternStartNode; i <= patternEndNode; i++)
                    accumulatedPattern += allTextNodes[i].Text;

                int patternEndIdx = accumulatedPattern.IndexOf(matched) + matched.Length;
                string afterPattern = patternEndIdx < accumulatedPattern.Length
                    ? accumulatedPattern.Substring(patternEndIdx)
                    : "";

                // Set start node = beforePattern + projectType
                allTextNodes[patternStartNode].Text = beforePattern + projectType;
                allTextNodes[patternStartNode].Space = SpaceProcessingModeValues.Preserve;

                // Set end node = afterPattern (only if different from start node)
                if (patternEndNode != patternStartNode)
                {
                    allTextNodes[patternEndNode].Text = afterPattern;
                    // Blank all MIDDLE nodes (between start and end of pattern only)
                    for (int i = patternStartNode + 1; i < patternEndNode; i++)
                        allTextNodes[i].Text = "";
                }
                else
                {
                    // Pattern was in single node - already handled above
                }
            }
        }

        // ══════════════════════════════════════════════════════════════════════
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

        private void ReplaceSoftwareTable(Body body, List<TechProposal.SoftwareItem> items)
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
                            newRow = new TableRow(MakeCell(sr + "."), MakeCell(item.Particular ?? ""), MakeCell(item.Software ?? ""));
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
            pPr.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.NumberingProperties>()?.Remove();
            pPr.Append(new DocumentFormat.OpenXml.Wordprocessing.NumberingProperties(
                new DocumentFormat.OpenXml.Wordprocessing.NumberingId { Val = 0 }));
            foreach (var run in para.Elements<Run>().ToList()) run.Remove();
            para.Append(new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));
        }

        private Paragraph MakeBodyNumberedParagraph(string text) =>
            new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "3BodyNumbered" }),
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
                    new RunProperties(new Bold { Val = new DocumentFormat.OpenXml.OnOffValue(false) }),
                    new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve }));

        private TableCell MakeCell(string text, bool bold = false)
        {
            var run = new Run(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            if (bold) run.PrependChild(new RunProperties(new Bold()));
            return new TableCell(
                new TableCellProperties(new TableCellWidth { Type = TableWidthUnitValues.Auto }),
                new Paragraph(run));
        }

        // Add empty spacing paragraph before a heading to match template layout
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