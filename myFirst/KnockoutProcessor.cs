using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using static myFirst.MainForm;

namespace myFirst
{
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


        public KnockoutResult ApplyKnockout(int cutoff, int round, int firstKnockoutRound)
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
                    CategoryCount = 6,

                    // ✅ NEW
                    FirstKnockoutRound = firstKnockoutRound
                };
                // Sort all relevant sheets by score before any knockout logic
                SortStandingSheetByScore(shtIndStand, IS);
                //SortStandingSheetByScore(shtTeamStanding, TS);
                SortStandingSheetByScore(shtFStanding, FS);
                SortStandingSheetByScore(shtJStanding, JS);
                SortStandingSheetByScore(shtMStanding, MS);

                // ✅ Get top teams first
                var topTeams = this.GetTop6Teams();

                // ✅ Now pass them in
                var qualification = GetQualifiedPilotIDs(input, topTeams, round);


                var teamBonusIDs = this.GetPilotIDsFromTop6TeamsOnly(shtPilots, topTeams, qualification.AllQualified);

                var finalFlyingOrderList = qualification.AllQualified.Union(teamBonusIDs).Distinct().ToList();

                UpdateFlyingOrderAfterKO(finalFlyingOrderList);
                AugmentCategoriesWithOverall(qualification, shtPilots, Plts);

                ApplyDNQToSheet(shtIndStand, qualification.Overall, IS, round);

                if (round == input.FirstKnockoutRound)
                {
                    // First knockout — determine unqualified and mark them DNQ
                    var allIDs = GetAllPilotIDs(shtFStanding, FS);
                    var unqualified = allIDs.Except(qualification.Female, StringComparer.OrdinalIgnoreCase).ToHashSet();
                    ApplyDNQToSheet_FromDNQSet(shtFStanding, unqualified, FS, round);
                }
                else
                {
                    // Later rounds — preserve previous DNQ markings
                    var previouslyDNQ = GetPreviouslyDNQdPilotIDs(shtFStanding, FS, round);
                    ApplyDNQToSheet_FromDNQSet(shtFStanding, previouslyDNQ, FS, round);
                }

                if (round == input.FirstKnockoutRound)
                {
                    // First knockout — determine unqualified and mark them DNQ
                    var allIDs = GetAllPilotIDs(shtJStanding, JS);
                    var unqualified = allIDs.Except(qualification.Junior, StringComparer.OrdinalIgnoreCase).ToHashSet();
                    ApplyDNQToSheet_FromDNQSet(shtJStanding, unqualified, JS, round);
                }
                else
                {
                    // Later rounds — preserve previous DNQ markings
                    var previouslyDNQ = GetPreviouslyDNQdPilotIDs(shtJStanding, JS, round);
                    ApplyDNQToSheet_FromDNQSet(shtJStanding, previouslyDNQ, JS, round);
                }

                if (round == input.FirstKnockoutRound)
                {
                    // First knockout — determine unqualified and mark them DNQ
                    var allIDs = GetAllPilotIDs(shtMStanding, MS);
                    var unqualified = allIDs.Except(qualification.Master, StringComparer.OrdinalIgnoreCase).ToHashSet();
                    ApplyDNQToSheet_FromDNQSet(shtMStanding, unqualified, MS, round);
                }
                else
                {
                    // Later rounds — preserve previous DNQ markings
                    var previouslyDNQ = GetPreviouslyDNQdPilotIDs(shtMStanding, MS, round);
                    ApplyDNQToSheet_FromDNQSet(shtMStanding, previouslyDNQ, MS, round);
                }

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
        private static void ApplyDNQToSheet_FromDNQSet(
    ExcelWorksheet sheet,
    HashSet<string> dnqSet,
    IStandingFormat format,
    int round)
        {
            int col = format.Score + round;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (dnqSet.Contains(id))
                {
                    sheet.Cells[r, col].Value = "DNQ";
                    sheet.Cells[r, col+1].Value = "DNQ";
                }
                // ✅ Do NOT overwrite anything else — the sheet is the truth
            }
        }
        private static List<string> GetAllPilotIDs(ExcelWorksheet sheet, IStandingFormat format)
        {
            var all = new List<string>();
            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (!string.IsNullOrWhiteSpace(id))
                    all.Add(id);
            }
            return all;
        }
        private static QualificationResult GetQualifiedPilotIDs(KnockoutInputs input, HashSet<string> topTeams, int knockoutRound)
        {
            var result = new QualificationResult();

            // Collect any pilots previously DNQ’d in any category at this round
            var previouslyDNQ = new HashSet<string>(
                GetPreviouslyDNQdPilotIDs(input.ShtIndStand!, input.IS, knockoutRound)
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtFStanding, input.FS, knockoutRound))
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtJStanding, input.JS, knockoutRound))
                .Union(GetPreviouslyDNQdPilotIDs(input.ShtMStanding, input.MS, knockoutRound)),
                StringComparer.OrdinalIgnoreCase);

            // Step 1: Compute top N scorers from the individual standing sheet
            var scored = new List<(string id, double score)>();
            for (int r = 3; input.ShtIndStand?.Cells[r, input.IS.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(input.ShtIndStand, r, input.IS.PilotID);
                if (string.IsNullOrWhiteSpace(id) || previouslyDNQ.Contains(id)) continue;

                if (double.TryParse(input.ShtIndStand.Cells[r, input.IS.Score]?.Value?.ToString(), out double score))
                    scored.Add((id, score));
            }

            var sorted = scored.OrderBy(p => p.score).ToList();
            if (sorted.Count <= input.TopCount)
                result.Overall.AddRange(sorted.Select(p => p.id));
            else
            {
                double cutoffScore = sorted[input.TopCount - 1].score;
                result.Overall.AddRange(sorted.Where(p => p.score <= cutoffScore).Select(p => p.id));
            }

            // Step 2: Handle Female, Junior, Master using knockout round logic
            if (knockoutRound == input.FirstKnockoutRound)
            {
                // ✅ First knockout round — compute fresh top 6 from score
                var processor = new KnockoutProcessor(
                    input.ShtIndStand!, input.ShtFStanding, input.ShtJStanding,
                    input.ShtMStanding, input.ShtTeamStanding, null!, input.ShtPilots, null!
                );

                result.Female = processor.GetTopNPilotIDs(input.FS, input.ShtFStanding, input.CategoryCount);
                result.Junior = processor.GetTopNPilotIDs(input.JS, input.ShtJStanding, input.CategoryCount);
                result.Master = processor.GetTopNPilotIDs(input.MS, input.ShtMStanding, input.CategoryCount);
            }
            else
            {
                // ✅ Later knockout rounds — preserve frozen DNQ from previous round
                result.Female = GetQualifiedFromSheet(input.ShtFStanding, input.FS, knockoutRound);
                result.Junior = GetQualifiedFromSheet(input.ShtJStanding, input.JS, knockoutRound);
                result.Master = GetQualifiedFromSheet(input.ShtMStanding, input.MS, knockoutRound);
            }

            return result;
        }


        private static List<string> GetQualifiedFromSheet(ExcelWorksheet sheet, IStandingFormat format, int round)
        {
            var qualified = new List<string>();
            int col = format.Score + round-1;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                var val = sheet.Cells[r, col]?.Value?.ToString();
                if (!string.Equals(val, "DNQ", StringComparison.OrdinalIgnoreCase))
                {
                    qualified.Add(id);
                }
            }

            return qualified;
        }

        private void AugmentCategoriesWithOverall(
    QualificationResult qualification,
    ExcelWorksheet pilotsSheet,
    PFormat pilotFormat)
        {
            // Add overall-qualified females to the female list
            var allFemales = GetAllPilotIDsByGender(pilotsSheet, "F", pilotFormat);
            var overallFemales = qualification.Overall.Intersect(allFemales);
            //qualification.Female = qualification.Female.Union(overallFemales).Distinct().ToList();

            // Add overall-qualified juniors to the junior list
            var allJuniors = GetAllPilotIDsByJuniorFlag(pilotsSheet, pilotFormat);
            var overallJuniors = qualification.Overall.Intersect(allJuniors);
            //qualification.Junior = qualification.Junior.Union(overallJuniors).Distinct().ToList();
            
            var allMasters = GetAllPilotIDsByMasterFlag(pilotsSheet, pilotFormat);
            var overallMasters = qualification.Overall.Intersect(allMasters);
            //qualification.Master = qualification.Master.Union(overallMasters).Distinct().ToList();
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

        private static HashSet<string> GetPreviouslyDNQdPilotIDs(
    ExcelWorksheet sheet,
    IStandingFormat format,
    int round)
        {
            var dnqSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int col = format.Score + round-1;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (sheet.Cells[r, col]?.Value?.ToString() == "DNQ")
                {
                    dnqSet.Add(id);
                }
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
        public List<string> GetTopNPilotIDs(
    IStandingFormat format,
    ExcelWorksheet sheet,
    int count,
    HashSet<string>? excluded = null)
        {
            var scored = new List<(string ID, double Score)>();

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                // ✅ Skip excluded (previously DNQ) pilots
                if (excluded != null && excluded.Contains(id))
                    continue;

                if (double.TryParse(sheet.Cells[r, format.Score]?.Value?.ToString(), out double score))
                {
                    scored.Add((id, score));
                }
            }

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
        private void SortStandingSheetByScore(ExcelWorksheet sheet, IStandingFormat format)
        {
            var rows = new List<(int RowIndex, string ID, double? Score)>();

            for (int r = 3; sheet.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                double? score = null;

                var scoreVal = sheet.Cells[r, format.Score]?.Value?.ToString();
                if (double.TryParse(scoreVal, out double parsed))
                    score = parsed;

                rows.Add((r, id, score));
            }

            var sorted = rows
                .OrderBy(t => t.Score.HasValue ? 0 : 1)
                .ThenBy(t => t.Score ?? double.MaxValue)
                .ToList();

            for (int i = 0; i < sorted.Count; i++)
            {
                int targetRow = i + 3;
                int sourceRow = sorted[i].RowIndex;

                for (int c = 1; c <= 30; c++) // extend this if more columns are used
                {
                    sheet.Cells[targetRow, c].Value = sheet.Cells[sourceRow, c].Value;
                }
            }
        }



        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

        
    }
    
}
