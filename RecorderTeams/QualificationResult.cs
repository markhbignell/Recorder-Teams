using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using static RecorderTeams.MainForm;

namespace RecorderTeams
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
        public ExcelWorksheet ShtIndStand { get; set; } = null!;
        public ExcelWorksheet ShtFStanding { get; set; } = null!;
        public ExcelWorksheet ShtJStanding { get; set; } = null!;
        public ExcelWorksheet ShtMStanding { get; set; } = null!;
        public ExcelWorksheet ShtTeamStanding { get; set; } = null!;
        public ExcelWorksheet ShtPilots { get; set; } = null!;
        public ExcelWorksheet ShtIndividualRaw { get; set; } = null!;
        public ExcelWorksheet ShtCountry { get; set; } = null!;

        public ISFormat IS { get; set; } = null!;
        public FSFormat FS { get; set; } = null!;
        public JSFormat JS { get; set; } = null!;
        public MSFormat MS { get; set; } = null!;
        public PFormat Plts { get; set; } = null!;
        public TSFormat TS { get; set; } = null!;

        public int TopCount { get; set; }
        public int CategoryCount { get; set; }
        public int FirstKnockoutRound { get; set; }
    }

}
