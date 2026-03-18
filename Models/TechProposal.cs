using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;

namespace Proposal_Form.Models
{
    public class TechProposal
    {
        // ── Header placeholders ─────────────────────────────────────────────
        [Required(ErrorMessage = "Client Name is required")]
        [Display(Name = "Client Name")]
        public string ClientName { get; set; }          // replaces XYZ (ALL occurrences)

        [Required(ErrorMessage = "Project Capacity is required")]
        [Display(Name = "Project Capacity (MW)")]
        public string ProjectCapacity { get; set; }     // replaces XX

        [Required(ErrorMessage = "Project Type is required")]
        [Display(Name = "Project Type")]
        public string ProjectType { get; set; }         // replaces Solar/Wind/BESS/Hybrid

        [Required(ErrorMessage = "State is required")]
        [Display(Name = "State")]
        public string State { get; set; }               // replaces ABC (ALL occurrences)

        [Required(ErrorMessage = "Enquiry Date is required")]
        [Display(Name = "Enquiry Date")]
        [DataType(DataType.Date)]
        public DateTime? EnquiryDate { get; set; }      // replaces DD.MM.YYYY

        // ── Considerations ──────────────────────────────────────────────────
        public List<ItemSelection> Considerations { get; set; } = new();

        /// <summary>Category master toggle: key = category name, value = "Yes"/"No"</summary>
        public Dictionary<string, string> CategorySelections { get; set; } = new();

        // FIX: Extra / job-specific considerations (free-text box in UI)
        public string ExtraConsiderations { get; set; }

        // ── Exclusions ──────────────────────────────────────────────────────
        public List<ItemSelection> Exclusions { get; set; } = new();

        // ── Softwares ───────────────────────────────────────────────────────
        public List<SoftwareItem> Softwares { get; set; } = new();

        // ────────────────────────────────────────────────────────────────────
        public class ItemSelection
        {
            public string Text { get; set; }
            public string Selected { get; set; } = "Yes";
            public string Category { get; set; }   // null for Exclusion items
            public string Style { get; set; }   // original Word style name
        }

        public class SoftwareItem
        {
            public string SrNo { get; set; }
            public string Particular { get; set; }
            public string Software { get; set; }
            public string Selected { get; set; } = "Yes";
        }
    }
}