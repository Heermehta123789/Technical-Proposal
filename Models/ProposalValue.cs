using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;

namespace Proposal_Form.Models
{
    public class ProposalValue
    {
        // ── Header placeholders ─────────────────────────────────────────────
        [Required(ErrorMessage = "Client Name is required")]
        [Display(Name = "Client Name")]
        public string ClientName { get; set; }

        [Required(ErrorMessage = "Project Capacity is required")]
        [Display(Name = "Project Capacity (MW)")]
        public string ConsultantName { get; set; }

        [Required(ErrorMessage = "Location/State is required")]
        [Display(Name = "Project Location / State")]
        public string Location { get; set; }

        [Required(ErrorMessage = "Enquiry Date is required")]
        [Display(Name = "Enquiry Date")]
        [DataType(DataType.Date)]
        public DateTime? Date { get; set; }

        // ── Considerations ──────────────────────────────────────────────────
        public List<ItemSelection> Considerations { get; set; } = new();
        public Dictionary<string, string> CategorySelections { get; set; } = new();

        // Extra job-specific considerations (free-text textarea)
        public string ExtraConsiderations { get; set; }

        // ── Exclusions ──────────────────────────────────────────────────────
        public List<ItemSelection> Exclusions { get; set; } = new();

        // ADDED: Extra job-specific exclusions (free-text textarea)
        public string ExtraExclusions { get; set; }

        // ── Softwares ───────────────────────────────────────────────────────
        public List<SoftwareItem> Softwares { get; set; } = new();

        public class ItemSelection
        {
            public string Text { get; set; }
            public string Selected { get; set; } = "Yes";
            public string Category { get; set; }
            public string Style { get; set; }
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