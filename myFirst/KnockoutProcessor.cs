using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using static myFirst.MainForm;

namespace myFirst
{
    public class KnockoutResult
    {
        public bool Success { get; set; }
        public string Message { get; set; } = "";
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
    }

    public class QualificationResult
    {
        public List<string> Overall { get; set; } = [];
        public List<string> Female { get; set; } = [];
        public List<string> Junior { get; set; } = new();
        public List<string> Master { get; set; } = new();
        public List<string> AllQualified =>
                Overall.Concat(Female).Concat(Junior).Concat(Master).Distinct().ToList();
    }
    public class KnockoutProcessor(
    ExcelWorksheet shtIndStand,
    ExcelWorksheet shtFStanding,
    ExcelWorksheet shtJStanding,
    ExcelWorksheet shtMStanding,
    ExcelWorksheet shtTeamStanding,
    ExcelWorksheet shtFlyingOrder,
    ExcelWorksheet shtPilots,
    ExcelWorksheet shtCountry)
    {
        private readonly ExcelWorksheet shtIndStand = shtIndStand;
        private readonly ExcelWorksheet shtFStanding = shtFStanding;
        private readonly ExcelWorksheet shtJStanding = shtJStanding;
        private readonly ExcelWorksheet shtMStanding = shtMStanding;
        private readonly ExcelWorksheet shtTeamStanding = shtTeamStanding;
        private readonly ExcelWorksheet shtFlyingOrder = shtFlyingOrder;
        private readonly ExcelWorksheet shtPilots = shtPilots;
        private readonly ExcelWorksheet shtCountry = shtCountry;

        private static readonly ISFormat IS = new();
        private static readonly FSFormat FS = new();
        private static readonly FOFormat FO = new();
        private static readonly PFormat Plts = new();
        private static readonly TSFormat TS = new();
        private static readonly JSFormat JS = new();
        private static readonly MSFormat MS = new();

        public Action? SaveWorkbookHook { get; set; }
        public Action? LoadAllDataHook { get; set; }


        public KnockoutResult ApplyKnockout(int cutoff, int round)
        {
            var result = new KnockoutResult();

            if (cutoff == 0)
            {
                result.Success = false;
                result.Message = "Invalid cutoff value for knockout processing.";
                return result;
            }

            try
            {
                var input = new KnockoutInputs
                {
                    ShtIndStand = shtIndStand,
                    ShtFStanding = shtFStanding,
                    ShtJStanding = shtJStanding,
                    ShtMStanding = shtMStanding,
                    ShtPilots = shtPilots,
                    ShtTeamStanding = shtTeamStanding,

                    IS = IS,
                    FS = FS,
                    JS = JS,
                    MS = MS,

                    Plts = Plts,
                    TS = TS,

                    TopCount = cutoff,
                    CategoryCount = 6
                };

                // ✅ Get top teams first
                var topTeams = this.GetTop6Teams();

                // ✅ Now pass them in
                var qualification = GetQualifiedPilotIDs(input, topTeams);

                var teamBonusIDs = this.GetPilotIDsFromTop6TeamsOnly(shtPilots, topTeams, qualification.AllQualified);

                var finalFlyingOrderList = qualification.AllQualified.Union(teamBonusIDs).Distinct().ToList();

                UpdateFlyingOrderAfterKO(finalFlyingOrderList);
                AugmentCategoriesWithOverall(qualification, shtPilots, Plts);

                ApplyDNQToSheet(shtIndStand, qualification.Overall, IS, round);
                ApplyDNQToSheet(shtFStanding, qualification.AllQualified, FS, round);
                ApplyDNQToSheet(shtJStanding, qualification.AllQualified, JS, round);
                ApplyDNQToSheet(shtMStanding, qualification.AllQualified, MS, round);

                ApplyDNQToTeams(topTeams, round);

                SaveWorkbookHook?.Invoke();
                LoadAllDataHook?.Invoke();

                result.Success = true;
                result.Message = "Knockout applied successfully.";
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.Message = $"Error during knockout processing: {ex.Message}";
            }

            return result;
        }

        private static QualificationResult GetQualifiedPilotIDs(KnockoutInputs input, HashSet<string> topTeams)
        {
            var result = new QualificationResult();
            var scored = new List<(string id, double score)>();

            // Step 1–3: Top N overall pilots (lowest scores)
            for (int r = 3; input.ShtIndStand?.Cells[r, input.IS.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(input.ShtIndStand, r, input.IS.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (double.TryParse(input.ShtIndStand.Cells[r, input.IS.Score]?.Value?.ToString(), out double score))
                {
                    scored.Add((id, score));
                }
            }

            var sorted = scored.OrderBy(p => p.score).ToList();

            if (sorted.Count <= input.TopCount)
                result.Overall.AddRange(sorted.Select(p => p.id));
            else
            {
                double cutoffScore = sorted[input.TopCount - 1].score;
                result.Overall.AddRange(sorted.Where(p => p.score <= cutoffScore).Select(p => p.id));
            }

            // Step 4: Gather previously DNQ'd pilots
            var previouslyDNQ = new HashSet<string>(
                GetPreviouslyDNQdPilotIDs(input.ShtIndStand!, input.IS)
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtFStanding, input.FS))
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtJStanding, input.JS))
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtMStanding, input.MS)),
                StringComparer.OrdinalIgnoreCase);

            // Step 5: Apply category exceptions
            AddCategoryExceptions(result.Female, input.ShtFStanding, input.FS, input.CategoryCount,
                GetPreviouslyDNQdPilotIDs(input.ShtFStanding, input.FS).ToHashSet(),
                topTeams, input.ShtPilots, input.Plts);

            AddCategoryExceptions(result.Junior, input.ShtJStanding, input.JS, input.CategoryCount,
                GetPreviouslyDNQdPilotIDs(input.ShtJStanding, input.JS).ToHashSet(),
                topTeams, input.ShtPilots, input.Plts);

            AddCategoryExceptions(result.Master, input.ShtMStanding, input.MS, input.CategoryCount,
                GetPreviouslyDNQdPilotIDs(input.ShtMStanding, input.MS).ToHashSet(),
                topTeams, input.ShtPilots, input.Plts);

            // Step 6: Remove permanently DNQ'd pilots from all lists
            result.Overall = result.Overall.Where(id => !previouslyDNQ.Contains(id)).ToList();
            result.Female = result.Female.Where(id => !previouslyDNQ.Contains(id)).ToList();
            result.Junior = result.Junior.Where(id => !previouslyDNQ.Contains(id)).ToList();
            result.Master = result.Master.Where(id => !previouslyDNQ.Contains(id)).ToList();

            // Step 7: Guarantee top 6 in Female & Junior
            var topFemales = new KnockoutProcessor(
                input.ShtIndStand!, input.ShtFStanding, input.ShtJStanding,
                input.ShtMStanding, input.ShtTeamStanding, null!, input.ShtPilots, null!
            ).GetTopNPilotIDs(input.FS, input.ShtFStanding, 6);

            var topJuniors = new KnockoutProcessor(
                input.ShtIndStand!, input.ShtFStanding, input.ShtJStanding,
                input.ShtMStanding, input.ShtTeamStanding, null!, input.ShtPilots, null!
            ).GetTopNPilotIDs(input.JS, input.ShtJStanding, 6);

            result.Female.AddRange(topFemales.Except(result.Female));
            result.Junior.AddRange(topJuniors.Except(result.Junior));

            return result;
        }






        private static void AddCategoryExceptions(
    List<string> qualified,
    ExcelWorksheet sheet,
    IStandingFormat format,
    int maxCategoryCount,
    HashSet<string> previouslyDNQ,
    HashSet<string> topTeams,
    ExcelWorksheet pilotSheet,
    PFormat pilotFormat)
        {
            var scoredPilots = new List<(string ID, double Score, string Team)>();

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id) || previouslyDNQ.Contains(id))
                    continue;

                int pilotRow = FindRowByPilotID(pilotSheet, pilotFormat.PilotID, id);
                string teamName = pilotRow > 0 ? GetCellText(pilotSheet, pilotRow, pilotFormat.Team) : "";

                if (!double.TryParse(sheet.Cells[r, format.Score]?.Value?.ToString(), out double score))
                    continue;

                scoredPilots.Add((id, score, teamName));
            }

            var sortedByScore = scoredPilots.OrderBy(p => p.Score).ToList();

            // Rule 1: Add pilots from top 6 teams
            foreach (var (id, _, team) in sortedByScore)
            {
                if (topTeams.Contains(team) && !qualified.Contains(id))
                {
                    qualified.Add(id);
                }
            }

            // Rule 2: Add top N category pilots by score
            foreach (var (id, _, _) in sortedByScore.Take(maxCategoryCount))
            {
                if (!qualified.Contains(id))
                {
                    qualified.Add(id);
                }
            }
        }

        private void AugmentCategoriesWithOverall(
    QualificationResult qualification,
    ExcelWorksheet pilotsSheet,
    PFormat pilotFormat)
        {
            // Add overall-qualified females to the female list
            var allFemales = GetAllPilotIDsByGender(pilotsSheet, "F", pilotFormat);
            var overallFemales = qualification.Overall.Intersect(allFemales);
            qualification.Female = qualification.Female.Union(overallFemales).Distinct().ToList();

            // Add overall-qualified juniors to the junior list
            var allJuniors = GetAllPilotIDsByJuniorFlag(pilotsSheet, pilotFormat);
            var overallJuniors = qualification.Overall.Intersect(allJuniors);
            qualification.Junior = qualification.Junior.Union(overallJuniors).Distinct().ToList();
            
            var allMasters = GetAllPilotIDsByMasterFlag(pilotsSheet, pilotFormat);
            var overallMasters = qualification.Overall.Intersect(allMasters);
            qualification.Master = qualification.Master.Union(overallMasters).Distinct().ToList();
        }
        private static HashSet<string> GetAllPilotIDsByGender(ExcelWorksheet sheet, string gender, PFormat format)
        {
            var ids = new HashSet<string>();
            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                string g = GetCellText(sheet, r, format.Gender);
                if (g.Equals(gender, StringComparison.OrdinalIgnoreCase))
                    ids.Add(id);
            }
            return ids;
        }
        private static HashSet<string> GetAllPilotIDsByMasterFlag(ExcelWorksheet sheet, PFormat format)
        {
            var ids = new HashSet<string>();
            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                string m = GetCellText(sheet, r, format.Master);
                if (m.Equals("Y", StringComparison.OrdinalIgnoreCase))
                    ids.Add(id);
            }
            return ids;
        }
        private static HashSet<string> GetAllPilotIDsByJuniorFlag(ExcelWorksheet sheet, PFormat format)
        {
            var ids = new HashSet<string>();
            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                string j = GetCellText(sheet, r, format.Junior);
                if (j.Equals("Y", StringComparison.OrdinalIgnoreCase))
                    ids.Add(id);
            }
            return ids;
        }

        private static void ApplyDNQToSheet(ExcelWorksheet sheet,  List<string> qualified, IStandingFormat format, int round)
        {
            int startCol = format.Score + round;
            int endCol = format.Score + round + 1;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                for (int col = startCol; col <= endCol; col++)
                {
                    if (!qualified.Contains(id))
                        sheet.Cells[r, col].Value = "DNQ";
                    else if (sheet.Cells[r, col].Value?.ToString() == "DNQ")
                        sheet.Cells[r, col].Value = null;
                }
            }
        }

        private static HashSet<string> GetPreviouslyDNQdPilotIDs(ExcelWorksheet sheet, IStandingFormat format)
        {
            HashSet<string> dnqSet = new();
            int colR7 = format.Score + 7;
            int colR8 = format.Score + 8;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                string? valR7 = sheet.Cells[r, colR7]?.Value?.ToString();
                string? valR8 = sheet.Cells[r, colR8]?.Value?.ToString();

                if (valR7 == "DNQ" || valR8 == "DNQ")
                    dnqSet.Add(id);
            }

            return dnqSet;
        }



        private void UpdateFlyingOrderAfterKO(List<string> qualified)
        {
            var pilotScores = qualified
                .Select(id =>
                {
                    int row = FindRowByPilotID(shtIndStand, IS.PilotID, id);
                    int score = int.MaxValue;
                    if (row > 0 && int.TryParse(GetCellText(shtIndStand, row, IS.Score), out int parsedScore))
                    {
                        score = parsedScore;
                    }
                    return (id, score); // 👈 Explicitly named tuple
                })
                .OrderByDescending(p => p.score)
                .ToList();

            int rowIdx = 3;
            int index = 1;

            foreach (var (id, _) in pilotScores)
            {
                int srcRow = FindRowByPilotID(shtPilots, Plts.PilotID, id);
                if (srcRow <= 0) continue;

                if (int.TryParse(id, out int intID))
                    shtFlyingOrder.Cells[rowIdx, FO.PilotID].Value = intID;
                else
                    shtFlyingOrder.Cells[rowIdx, FO.PilotID].Value = id;
                shtFlyingOrder.Cells[rowIdx, FO.Name].Value = GetCellText(shtPilots, srcRow, Plts.Name);
                shtFlyingOrder.Cells[rowIdx, FO.Team].Value = GetCellText(shtPilots, srcRow, Plts.Team);
                shtFlyingOrder.Cells[rowIdx, FO.Nation].Value = GetCellText(shtPilots, srcRow, Plts.Nation);
                shtFlyingOrder.Cells[rowIdx, FO.Position].Value = GetCellText(shtPilots, srcRow, Plts.TPos);
                shtFlyingOrder.Cells[rowIdx, FO.Gender].Value = GetCellText(shtPilots, srcRow, Plts.Gender);
                shtFlyingOrder.Cells[rowIdx, FO.Junior].Value = GetCellText(shtPilots, srcRow, Plts.Junior);
                shtFlyingOrder.Cells[rowIdx, FO.Master].Value = GetCellText(shtPilots, srcRow, Plts.Master);

                rowIdx++;
                index++;
            }

            for (; rowIdx < 1000; rowIdx++)
            {
                if (shtFlyingOrder.Cells[rowIdx, FO.PilotID].Value == null) break;
                for (int col = FO.PilotID; col <= FO.Master; col++)
                    shtFlyingOrder.Cells[rowIdx, col].Clear();
            }
        }

        public Dictionary<string, string> LoadTeamNameMap()
        {
            var t = new TFormat();
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            for (int r = 3; shtCountry?.Cells[r, t.Nation]?.Value != null; r++)
            {
                string abbr = GetCellText(shtCountry, r, t.Nation);
                string fullName = GetCellText(shtCountry, r, t.Name);

                if (!string.IsNullOrWhiteSpace(abbr) && !string.IsNullOrWhiteSpace(fullName))
                    map[abbr] = fullName;
            }

            return map;
        }

        public HashSet<string> GetTop6Teams(int topCount = 6)
        {
            var teamScores = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var previouslyDNQ = GetPreviouslyDNQdTeams();

            for (int r = 3; shtTeamStanding?.Cells[r, TS.Team]?.Value != null; r++)
            {
                string team = GetCellText(shtTeamStanding, r, TS.Team);
                if (string.IsNullOrWhiteSpace(team) || team.StartsWith("Indiv", StringComparison.OrdinalIgnoreCase))
                    continue;

                if (previouslyDNQ.Contains(team)) continue;

                if (int.TryParse(GetCellText(shtTeamStanding, r, TS.Score), out int score))
                {
                    if (!teamScores.ContainsKey(team) || score < teamScores[team])
                        teamScores[team] = score;
                }
            }

            return teamScores
                .OrderBy(t => t.Value)
                .Take(topCount)
                .Select(t => t.Key)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
        }
        public List<string> GetTopNPilotIDs(IStandingFormat format, ExcelWorksheet sheet, int count)
        {
            var scored = new List<(string ID, double Score)>();

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (double.TryParse(sheet.Cells[r, format.Score]?.Value?.ToString(), out double score))
                {
                    scored.Add((id, score));
                }
            }

            // ✅ Sort lowest-first — lowest score = best pilot
            return scored
                .OrderBy(p => p.Score)
                .Take(count)
                .Select(p => p.ID)
                .ToList();
        }


        private HashSet<string> GetPreviouslyDNQdTeams()
        {
            var dnqTeams = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int colR7 = TS.Score + 7;
            int colR8 = TS.Score + 8;

            for (int r = 3; shtTeamStanding?.Cells[r, TS.Team]?.Value != null; r++)
            {
                string team = GetCellText(shtTeamStanding, r, TS.Team);
                if (string.IsNullOrWhiteSpace(team)) continue;

                var r7 = shtTeamStanding.Cells[r, colR7]?.Value?.ToString();
                var r8 = shtTeamStanding.Cells[r, colR8]?.Value?.ToString();

                if (r7 == "DNQ" || r8 == "DNQ")
                    dnqTeams.Add(team);
            }

            return dnqTeams;
        }

        private static int FindRowByPilotID(ExcelWorksheet sheet, int idCol, string id)
        {
            for (int r = 3; r < 1000 && sheet.Cells[r, idCol]?.Value != null; r++)
            {
                if (sheet.Cells[r, idCol].Value?.ToString() == id)
                    return r;
            }
            return -1;
        }
        private void ApplyDNQToTeams(HashSet<string> qualifiedTeams, int round)
        {
            if (shtTeamStanding == null)
                return;

            int startCol = TS.Score + (round);  // e.g., for round 7 → column J
            int endCol = startCol + 1;

            for (int r = 3; shtTeamStanding.Cells[r, TS.Team]?.Value != null; r++)
            {
                string team = GetCellText(shtTeamStanding, r, TS.Team);
                if (string.IsNullOrWhiteSpace(team)) continue;

                bool isQualified = qualifiedTeams.Contains(team);

                for (int col = startCol; col <= endCol; col++)
                {
                    shtTeamStanding.Cells[r, col].Value = isQualified ? null : "DNQ";
                }
            }
        }
        private List<string> GetPilotIDsFromTop6TeamsOnly(
    ExcelWorksheet pilotSheet,
    HashSet<string> topTeams,
    List<string> alreadyQualified)
        {
            var ids = new List<string>();

            for (int r = 3; pilotSheet?.Cells[r, Plts.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(pilotSheet, r, Plts.PilotID);
                string teamName = GetCellText(pilotSheet, r, Plts.Team);

                if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(teamName))
                    continue;

                if (topTeams.Contains(teamName) && !alreadyQualified.Contains(id))
                {
                    ids.Add(id);
                }
            }

            return ids;
        }


        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

        
    }
    
}
