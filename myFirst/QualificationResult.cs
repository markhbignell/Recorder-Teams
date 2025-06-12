using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static myFirst.MainForm;

namespace myFirst
{
    public class KnockoutResult
    {
        public bool Success { get; set; }
        public string Message { get; set; } = "";
    }
    public class QualificationResult
    {
        public List<string> Overall { get; set; } = new();
        public List<string> Female { get; set; } = new();
        public List<string> Junior { get; set; } = new();
        public List<string> Master { get; set; } = new();

        public List<string> AllQualified =>
            Overall.Union(Female).Union(Junior).Union(Master).Distinct().ToList();
    }
    public class KnockoutInputs
    {
        public ExcelWorksheet ShtIndStand { get; set; } = default!;
        public ExcelWorksheet ShtFStanding { get; set; } = default!;
        public ExcelWorksheet ShtJStanding { get; set; } = default!;
        public ExcelWorksheet ShtMStanding { get; set; } = default!;
        public ExcelWorksheet ShtPilots { get; set; } = default!;
        public ExcelWorksheet ShtTeamStanding { get; set; } = default!;

        public IStandingFormat IS { get; set; } = default!;
        public IStandingFormat FS { get; set; } = default!;
        public IStandingFormat JS { get; set; } = default!;
        public IStandingFormat MS { get; set; } = default!;

        public PFormat Plts { get; set; } = default!;
        public TSFormat TS { get; set; } = default!;

        public int TopCount { get; set; } = 40;
        public int CategoryCount { get; set; } = 6;
        public int FirstKnockoutRound { get; set; }
    }
}
