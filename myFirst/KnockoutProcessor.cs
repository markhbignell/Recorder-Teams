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
    ExcelWorksheet shtIndividualRaw,
    ExcelWorksheet shtCountry)
    {
        private readonly ExcelWorksheet shtIndStand = shtIndStand;
        private readonly ExcelWorksheet shtFStanding = shtFStanding;
        private readonly ExcelWorksheet shtJStanding = shtJStanding;
        private readonly ExcelWorksheet shtMStanding = shtMStanding;
        private readonly ExcelWorksheet shtTeamStanding = shtTeamStanding;
        private readonly ExcelWorksheet shtFlyingOrder = shtFlyingOrder;
        private readonly ExcelWorksheet shtPilots = shtPilots;
        private readonly ExcelWorksheet shtIndividualRaw = shtIndividualRaw;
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


        public async Task<KnockoutResult> ApplyKnockout(int cutoff, int round, int firstKnockoutRound, bool sortByScoreDescending)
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
                    FirstKnockoutRound = firstKnockoutRound
                };

                // ✅ Sort standings before knockout logic
                SortCategorySheetByScoreWithTieBreakers(shtIndStand, IS, round);
                SortCategorySheetByScoreWithTieBreakers(shtFStanding, FS, round);
                SortCategorySheetByScoreWithTieBreakers(shtJStanding, JS, round);
                SortCategorySheetByScoreWithTieBreakers(shtMStanding, MS, round);
                SortTeamSheetByScoreWithTieBreakers(shtTeamStanding, TS, round);

                //UpdateAllCategoryRanks();
                WriteRanksToCategoryStanding(shtIndStand, IS);
                WriteRanksToCategoryStanding(shtFStanding, FS);
                WriteRanksToCategoryStanding(shtJStanding, JS);
                WriteRanksToCategoryStanding(shtMStanding, MS);

                // ✅ Get qualification results
                var topTeams = this.GetTop6Teams();
                var qualification = GetQualifiedPilotIDs(input, topTeams, round);

                var teamBonusIDs = GetPilotIDsFromTop6TeamsOnly(shtPilots, topTeams, qualification.AllQualified);
                var selectedPilotIDs = qualification.AllQualified
                    .Union(teamBonusIDs)
                    .Distinct()
                    .ToList();

                // ✅ Update flying order — note the inversion for KO mode
                await UpdateFlyingOrderAfterKO(selectedPilotIDs, !sortByScoreDescending);

                // ✅ Update category sheets with DNQs
                AugmentCategoriesWithOverall(qualification, shtPilots, Plts);

                ApplyCategoryDNQ(shtIndStand, IS, qualification.Overall, round, firstKnockoutRound);
                ApplyCategoryDNQ(shtFStanding, FS, qualification.Female, round, firstKnockoutRound);
                ApplyCategoryDNQ(shtJStanding, JS, qualification.Junior, round, firstKnockoutRound);
                ApplyCategoryDNQ(shtMStanding, MS, qualification.Master, round, firstKnockoutRound);

                // ✅ Teams
                ApplyDNQToTeams(topTeams, round);

                // ✅ Save and refresh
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


        /// <summary>
        /// Applies DNQ markings for a category sheet (Individual, Female, Junior, Master) 
        /// based on the current knockout round and qualification results.
        /// </summary>
        private static void ApplyCategoryDNQ(
    ExcelWorksheet sheet,
    IStandingFormat format,
    IEnumerable<string> qualifiedSet,
    int round,
    int firstKnockoutRound)
        {
            var qualifiedHashSet = qualifiedSet.ToHashSet();

            if (round == firstKnockoutRound)
            {
                var allIDs = GetAllPilotIDs(sheet, format);
                var unqualified = allIDs.Except(qualifiedHashSet, StringComparer.OrdinalIgnoreCase).ToHashSet();
                ApplyDNQToSheet_FromDNQSet(sheet, unqualified, format, round);
            }
            else
            {
                var allIDs = GetAllPilotIDs(sheet, format);
                var previouslyDNQ = GetPreviouslyDNQdPilotIDs(sheet, format, round-1);
                var newlyDNQ = allIDs.Except(qualifiedHashSet, StringComparer.OrdinalIgnoreCase);
                var totalDNQ = previouslyDNQ.Union(newlyDNQ, StringComparer.OrdinalIgnoreCase).ToHashSet();
                ApplyDNQToSheet_FromDNQSet(sheet, totalDNQ, format, round);
            }
        }


        private static void ApplyDNQToSheet_FromDNQSet(
     ExcelWorksheet sheet,
     HashSet<string> dnqSet,
     IStandingFormat format,
     int round)
        {
            int roundCol = format.Rounds[round - 1]; // safer than format.Score + round

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (dnqSet.Contains(id))
                {
                    sheet.Cells[r, roundCol].Value = "DNQ";
                    sheet.Cells[r, roundCol + 1].Value = "DNQ"; // optional propagation
                }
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
        private static QualificationResult GetQualifiedPilotIDs(
    KnockoutInputs input,
    HashSet<string> topTeams,
    int knockoutRound)
        {
            var result = new QualificationResult();

            // ✅ 1. Collect only pilots previously DNQ’d in INDIVIDUAL from the previous round
            int previousRound = Math.Max(knockoutRound - 1, input.FirstKnockoutRound);
            var previouslyDNQ = GetPreviouslyDNQdPilotIDs(input.ShtIndStand!, input.IS, previousRound);

            // ✅ 2. Build list of all eligible pilots from IndividualStanding (skip those DNQ before)
            var scored = new List<(string id, double score)>();
            int scoreColumn = input.IS.Score; // <-- total/cumulative score column

            for (int r = 3; input.ShtIndStand?.Cells[r, input.IS.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(input.ShtIndStand, r, input.IS.PilotID);
                if (string.IsNullOrWhiteSpace(id) || previouslyDNQ.Contains(id))
                    continue;

                if (double.TryParse(input.ShtIndStand.Cells[r, scoreColumn]?.Value?.ToString(), out double score))
                    scored.Add((id, score));
            }

            // ✅ 3. Sort ascending (lower score = better)
            var sorted = scored.OrderBy(p => p.score).ToList();

            // ✅ 4. Select top N with tie-aware cutoff
            if (sorted.Count == 0)
            {
                // No eligible pilots — shouldn't happen, but fail safely
                return result;
            }

            if (sorted.Count <= input.TopCount)
            {
                // If fewer than cutoff remain, all qualify
                result.Overall.AddRange(sorted.Select(p => p.id));
            }
            else
            {
                // Cutoff = score of Nth pilot
                double cutoffScore = sorted[input.TopCount - 1].score;

                // ✅ Include everyone tied at or below cutoff
                var qualified = sorted.TakeWhile(p => p.score <= cutoffScore).Select(p => p.id).ToList();
                result.Overall.AddRange(qualified);
            }

            // ✅ 5. Handle Female, Junior, Master categories independently
            if (knockoutRound == input.FirstKnockoutRound)
            {
                // First knockout: compute fresh Top N for each category
                var processor = new KnockoutProcessor(
                    input.ShtIndStand!,
                    input.ShtFStanding,
                    input.ShtJStanding,
                    input.ShtMStanding,
                    input.ShtTeamStanding,
                    null!,              // shtFlyingOrder not needed here
                    input.ShtPilots,
                    input.ShtIndividualRaw!,
                    null!               // shtCountry not needed here
                );

                result.Female = GetTopNPilotIDs(input.FS, input.ShtFStanding, input.CategoryCount);
                result.Junior = GetTopNPilotIDs(input.JS, input.ShtJStanding, input.CategoryCount);
                result.Master = GetTopNPilotIDs(input.MS, input.ShtMStanding, input.CategoryCount);
            }
            else
            {
                // Later rounds: read from sheets (which already froze DNQs)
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

        private static void AugmentCategoriesWithOverall(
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

            // ✅ 'round' is now the *previous* round number already
            int col = format.Score + round;

            for (int r = 3; sheet?.Cells[r, format.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(sheet, r, format.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                string? cellText = sheet.Cells[r, col]?.Value?.ToString()?.Trim();
                if (string.Equals(cellText, "DNQ", StringComparison.OrdinalIgnoreCase))
                {
                    dnqSet.Add(id);
                }
            }

            return dnqSet;
        }





        private Task UpdateFlyingOrderAfterKO(List<string> pilotIDs, bool reverseOrder)
        {
            int scoreColumn = IS.Score;
            int maxCmToTrack = 15;
            const int StartRow = 3;

            var pilotData = new List<(int pilotNo, double score, string name, string team,
                                      string nation, string gender, string junior, string master,
                                      int[] cmCounts)>();

            // --- Gather pilot data from Individual Standings ---
            for (int r = StartRow; shtIndStand?.Cells[r, IS.PilotID]?.Value != null; r++)
            {
                string? idText = GetCellText(shtIndStand, r, IS.PilotID)?.Trim();
                if (string.IsNullOrWhiteSpace(idText) || !pilotIDs.Contains(idText))
                    continue;

                int pilotNo = int.TryParse(idText, out int parsed) ? parsed : -1;
                double score = double.TryParse(shtIndStand.Cells[r, scoreColumn]?.Value?.ToString(), out double s)
                               ? s : double.MaxValue;

                string name = GetCellText(shtIndStand, r, IS.Name);
                string team = GetCellText(shtIndStand, r, IS.Team);
                string nation = GetCellText(shtIndStand, r, ISFormat.Nation);
                string gender = GetCellText(shtIndStand, r, ISFormat.Gender);
                string junior = GetCellText(shtIndStand, r, ISFormat.Junior);
                string master = GetCellText(shtIndStand, r, ISFormat.Master);

                int[] counts = new int[maxCmToTrack + 1];
                foreach (int col in IS.Rounds)
                {
                    string val = shtIndStand.Cells[r, col]?.Value?.ToString() ?? "";
                    if (int.TryParse(val, out int cm) && cm >= 0 && cm <= maxCmToTrack)
                        counts[cm]++;
                }

                pilotData.Add((pilotNo, score, name, team, nation, gender, junior, master, counts));
            }

            if (pilotData.Count == 0)
                return Task.CompletedTask;

            // --- Sort pilots: score first, then tie-breaks correctly ---
            IOrderedEnumerable<(int pilotNo, double score, string name, string team,
                                string nation, string gender, string junior, string master,
                                int[] cmCounts)> ordered;

            int maxIndex = pilotData.Max(p => p.cmCounts.Length) - 1;

            // For testing if needed:
            // reverseOrder = true;

            if (reverseOrder)
            {
                // ✅ Reverse order → lowest score first
                // Within equal scores → worse pilots (more 0s, 1s, 2s) fly earlier
                ordered = pilotData.OrderBy(p => p.score);

                for (int cm = 0; cm <= maxIndex; cm++)
                {
                    int i = cm;
                    ordered = ordered.ThenByDescending(p => i < p.cmCounts.Length ? p.cmCounts[i] : 0);
                }
            }
            else
            {
                // ✅ Normal order → highest score first
                // Within equal scores → better pilots (more 0s, fewer 1s, etc.) fly earlier
                ordered = pilotData.OrderByDescending(p => p.score);

                for (int cm = 0; cm <= maxIndex; cm++)
                {
                    int i = cm;
                    ordered = ordered.ThenBy(p => i < p.cmCounts.Length ? p.cmCounts[i] : 0);
                }
            }

            var sorted = ordered.ToList();

            // --- Write heading so you know the mode ---
            shtFlyingOrder.Cells[1, 1].Value =
                reverseOrder ? "KNOCKOUT (Reverse Order)" : "NORMAL FLYING ORDER";

            // --- Write sorted data to sheet ---
            int row = StartRow;
            foreach (var (pilotNo, score, name, team, nation, gender, junior, master, cmCounts) in sorted)
            {
                shtFlyingOrder.Cells[row, FO.PilotID].Value = pilotNo;
                shtFlyingOrder.Cells[row, FO.Name].Value = name;
                shtFlyingOrder.Cells[row, FO.Team].Value = team;
                shtFlyingOrder.Cells[row, FO.Nation].Value = nation;
                shtFlyingOrder.Cells[row, FO.Gender].Value = gender;
                shtFlyingOrder.Cells[row, FO.Junior].Value = junior;
                shtFlyingOrder.Cells[row, FO.Master].Value = master;
                shtFlyingOrder.Cells[row, FO.Score].Value = score;
                shtFlyingOrder.Cells[row, FO.Score].Style.Numberformat.Format = "0";

                for (int cm = 0; cm <= maxIndex; cm++)
                {
                    int col = FO.Score + 1 + cm;
                    shtFlyingOrder.Cells[row, col].Value =
                        cm < cmCounts.Length ? cmCounts[cm] : 0;
                }

                row++;
            }

            // --- Clear leftovers below last pilot ---
            while (shtFlyingOrder.Cells[row, FO.PilotID]?.Value != null)
            {
                for (int c = FO.PilotID; c <= FO.Score + maxIndex + 1; c++)
                    shtFlyingOrder.Cells[row, c].Value = null;
                row++;
            }

            return Task.CompletedTask;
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
        public static List<string> GetTopNPilotIDs(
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

            return [.. scored
                .OrderBy(p => p.Score)
                .Take(count)
                .Select(p => p.ID)];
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
        private static List<string> GetPilotIDsFromTop6TeamsOnly(ExcelWorksheet pilotSheet, HashSet<string> topTeams, List<string> alreadyQualified)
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

        private void SortTeamSheetByScoreWithTieBreakers_old(
    ExcelWorksheet teamSheet,
    ExcelWorksheet indStandSheet,
    TSFormat teamFormat,
    PFormat pilotFormat,
    int maxPrecision = 10)
        {
            var rows = new List<(List<object?> Data, int? Score, List<int> PrecisionCounts)>();

            int lastRow = teamSheet.Dimension.End.Row;
            int lastCol = teamSheet.Dimension.End.Column;

            for (int r = 3; r <= lastRow; r++)
            {
                if (teamSheet.Cells[r, teamFormat.Team]?.Value == null)
                    continue;

                var data = new List<object?>();
                for (int c = 1; c <= lastCol; c++)
                {
                    data.Add(teamSheet.Cells[r, c].Value);
                }

                int? score = null;
                if (int.TryParse(GetCellText(teamSheet, r, teamFormat.Score), out int parsedScore))
                {
                    score = parsedScore;
                }

                string teamName = GetCellText(teamSheet, r, teamFormat.Team);
                var counts = CountTeamPrecisionScores(indStandSheet, pilotFormat, teamName, maxPrecision);

                rows.Add((data, score, counts));
            }

            //System.Diagnostics.Debug.WriteLine("Before sort");
            //foreach (var row in rows)
            //{
            //    System.Diagnostics.Debug.WriteLine($"Team: {row.Data[teamFormat.Team - 1]}, Score: {row.Score}, Counts: {string.Join(",", row.PrecisionCounts)}");
            //}

            var sorted = rows
                .OrderBy(t => t.Score.HasValue ? 0 : 1)
                .ThenBy(t => t.Score ?? int.MaxValue)
                .ThenByDescending(t => t.PrecisionCounts, new StepwisePrecisionComparer())
                .ToList();

            //System.Diagnostics.Debug.WriteLine("After sort");
            //foreach (var row in sorted)
            //{
            //    System.Diagnostics.Debug.WriteLine($"Team: {row.Data[teamFormat.Team - 1]}, Score: {row.Score}, Counts: {string.Join(",", row.PrecisionCounts)}");
            //}

            // Clear existing rows
            for (int r = 3; r <= lastRow; r++)
            {
                for (int c = 1; c <= lastCol; c++)
                {
                    teamSheet.Cells[r, c].Clear();
                }
            }

            // Write sorted rows + update Rank
            int rowIndex = 3;
            foreach (var row in sorted)
            {
                teamSheet.Cells[rowIndex, 1].Value = rowIndex - 2; // Rank
                for (int c = 2; c <= row.Data.Count; c++)
                {
                    teamSheet.Cells[rowIndex, c].Value = row.Data[c - 1];
                }
                rowIndex++;
            }
        }
        private static void SortTeamSheetByScoreWithTieBreakers(
    ExcelWorksheet sheet,
    TSFormat format,
    int currentRoundIndex)
        {
            int startRow = 3;
            int endRow = sheet.Dimension.End.Row;
            int lastCol = sheet.Dimension.End.Column;

            // Determine previous knockout round column (e.g., round 8 if current is 9)
            int previousRoundCol = format.Rounds[currentRoundIndex - 2];

            var activeRows = new List<List<object>>();
            var dnqRows = new List<List<object>>();

            // 1️⃣ Split teams into active and DNQ groups
            for (int row = startRow; row <= endRow; row++)
            {
                var rowData = new List<object>();
                for (int col = 1; col <= lastCol; col++)
                    rowData.Add(sheet.Cells[row, col].Value);

                var dnqValue = sheet.Cells[row, previousRoundCol].Text?.Trim().ToUpper();
                if (dnqValue == "DNQ")
                    dnqRows.Add(rowData);
                else
                    activeRows.Add(rowData);
            }

            // 2️⃣ Sort only active teams ASCENDING (lower score is better ✅)
            activeRows = [.. activeRows
                .OrderBy(r =>
                {
                    double.TryParse(r[format.Score - 1]?.ToString(), out var score);
                    return score;
                })
                .ThenBy(r => r[format.Team - 1]?.ToString())];

            // 3️⃣ Combine: active first, DNQ teams below them
            var finalRows = activeRows.Concat(dnqRows).ToList();

            // 4️⃣ Write the combined list back to the sheet
            int writeRow = startRow;
            foreach (var rowData in finalRows)
            {
                for (int col = 1; col <= lastCol; col++)
                {
                    sheet.Cells[writeRow, col].Value = rowData[col - 1];
                }
                writeRow++;
            }

            // 5️⃣ Optional: clear leftover rows
            for (int row = writeRow; row <= endRow; row++)
            {
                for (int col = 1; col <= lastCol; col++)
                {
                    sheet.Cells[row, col].Clear();
                }
            }
        }



        private List<int> CountTeamPrecisionScores(
    ExcelWorksheet indStandSheet,
    PFormat pilotFormat,
    string teamName,
    int maxPrecision)
        {
            var counts = Enumerable.Repeat(0, maxPrecision + 1).ToList();

            int lastRow = indStandSheet.Dimension.End.Row;
            int lastCol = indStandSheet.Dimension.End.Column;

            for (int r = 3; r <= lastRow; r++)
            {
                string pilotID = GetCellText(indStandSheet, r, IS.PilotID);
                if (string.IsNullOrWhiteSpace(pilotID))
                    continue;

                int pilotRow = FindRowByPilotID(shtPilots, pilotFormat.PilotID, pilotID);
                if (pilotRow <= 0)
                    continue;

                string pilotTeam = GetCellText(shtPilots, pilotRow, pilotFormat.Team);
                if (!pilotTeam.Equals(teamName, StringComparison.OrdinalIgnoreCase))
                    continue;

                for (int c = IS.Score + 1; c <= lastCol; c++)
                {
                    if (int.TryParse(GetCellText(indStandSheet, r, c), out int val))
                    {
                        if (val >= 0 && val <= maxPrecision)
                            counts[val]++;
                    }
                }
            }

            return counts;
        }

        private class StepwisePrecisionComparer : IComparer<List<int>>
        {
            public int Compare(List<int>? x, List<int>? y)
            {
                if (x == null || y == null) return 0;

                for (int i = 0; i < Math.Min(x.Count, y.Count); i++)
                {
                    int cmp = y[i].CompareTo(x[i]); // More is better
                    if (cmp != 0)
                        return cmp;
                }

                return 0; // Fully tied
            }
        }


        private static void SortCategorySheetByScoreWithTieBreakers(
    ExcelWorksheet sheet,
    IStandingFormat format,
    int currentRoundIndex)
        {
            if (sheet == null) return;

            int startRow = 3;
            int endRow = sheet.Dimension.End.Row;
            int lastCol = sheet.Dimension.End.Column;
            int previousRoundCol = format.Rounds[currentRoundIndex - 2];
            int maxCmToTrack = 15; // Adjust if larger scores possible

            var activeRows = new List<(List<object> rowData, double score, int[] cmCounts)>();
            var dnqRows = new List<List<object>>();

            // 1️⃣ Split active vs DNQ rows and precompute tie-break data
            for (int row = startRow; row <= endRow; row++)
            {
                var rowData = new List<object>();
                for (int col = 1; col <= lastCol; col++)
                    rowData.Add(sheet.Cells[row, col].Value);

                string dnqValue = sheet.Cells[row, previousRoundCol].Text?.Trim().ToUpper() ?? "";
                if (dnqValue == "DNQ")
                {
                    dnqRows.Add(rowData);
                    continue;
                }

                // total (cumulative) score
                double.TryParse(sheet.Cells[row, format.Score]?.Value?.ToString(), out double score);

                // Count 0 cm, 1 cm, 2 cm … occurrences from rounds
                int[] cmCounts = new int[maxCmToTrack + 1];
                foreach (int colIndex in format.Rounds)
                {
                    string val = sheet.Cells[row, colIndex]?.Value?.ToString() ?? "";
                    if (int.TryParse(val, out int cm) && cm >= 0 && cm <= maxCmToTrack)
                        cmCounts[cm]++;
                }

                activeRows.Add((rowData, score, cmCounts));
            }

            // 2️⃣ Sort active rows: lowest score first, then tie-break counts
            activeRows = [.. activeRows
                .OrderBy(p => p.score)
                .ThenByDescending(p => p.cmCounts[0])
                .ThenByDescending(p => p.cmCounts[1])
                .ThenByDescending(p => p.cmCounts[2])
                .ThenByDescending(p => p.cmCounts[3])
                .ThenByDescending(p => p.cmCounts[4])
                .ThenByDescending(p => p.cmCounts[5])
                .ThenByDescending(p => p.cmCounts[6])
                .ThenByDescending(p => p.cmCounts[7])
                .ThenByDescending(p => p.cmCounts[8])
                .ThenByDescending(p => p.cmCounts[9])];

            // 3️⃣ Combine active first, DNQ rows below
            var finalRows = activeRows.Select(a => a.rowData).Concat(dnqRows).ToList();

            // 4️⃣ Write combined data back
            int writeRow = startRow;
            foreach (var rowData in finalRows)
            {
                for (int col = 1; col <= lastCol; col++)
                    sheet.Cells[writeRow, col].Value = rowData[col - 1];
                sheet.Cells[writeRow, format.Rank].Value = writeRow - 2; // refresh rank numbers
                writeRow++;
            }

            // 5️⃣ Clear any leftover rows
            for (int row = writeRow; row <= endRow; row++)
                for (int col = 1; col <= lastCol; col++)
                    sheet.Cells[row, col].Clear();
        }
        // === Tie-break comparison logic (same as used in UpdateFlyingOrderAfterKO) ===
        public static class PilotTieBreaker
        {
            /// <summary>
            /// Compare two pilots: lowest total score wins, then by 0s, 1s, 2s, etc.
            /// </summary>
            public static int Compare((double Score, int[] Rounds) a, (double Score, int[] Rounds) b)
            {
                int cmp = a.Score.CompareTo(b.Score); // lower = better
                if (cmp != 0) return cmp;

                for (int val = 0; val <= 15; val++)
                {
                    int countA = a.Rounds.Count(x => x == val);
                    int countB = b.Rounds.Count(x => x == val);
                    if (countA != countB)
                        return -countA.CompareTo(countB); // more 0s → better
                }
                return 0;
            }
        }


        // === Rank + order update logic for any standings sheet ===
        private static void WriteRanksToCategoryStanding(ExcelWorksheet sheet, IStandingFormat format)
        {
            if (sheet == null) return;

            int startRow = 3;
            int currentRank = 1;
            int pilotsAtCurrentRank = 0;
            double? lastScore = null;

            // Loop over each pilot row
            for (int r = startRow; sheet.Cells[r, format.PilotID].Value != null; r++)
            {
                string rankText = sheet.Cells[r, format.Rank]?.Value?.ToString()?.Trim() ?? "";
                bool isDNQ = rankText.Equals("DNQ", StringComparison.OrdinalIgnoreCase);

                string scoreText = sheet.Cells[r, format.Score]?.Value?.ToString()?.Trim() ?? "";
                double score = double.TryParse(scoreText, out var s) ? s : double.MaxValue;

                // ✅ Skip DNQs (keep previous rank)
                if (isDNQ)
                    continue;

                if (lastScore == null)
                {
                    // First pilot
                    sheet.Cells[r, format.Rank].Value = currentRank;
                    pilotsAtCurrentRank = 1;
                }
                else if (Math.Abs(score - lastScore.Value) < 0.0001)
                {
                    // Same score -> same rank
                    sheet.Cells[r, format.Rank].Value = currentRank;
                    pilotsAtCurrentRank++;
                }
                else
                {
                    // Different score -> next competition rank
                    currentRank += pilotsAtCurrentRank;
                    sheet.Cells[r, format.Rank].Value = currentRank;
                    pilotsAtCurrentRank = 1;
                }

                lastScore = score;
            }
        }







        private void WriteRanksToTeamStanding(
    ExcelWorksheet shtTeamStanding,
    TSFormat TS,
    ExcelWorksheet shtIndRaw,
    ISFormat IS)
        {
            var teams = new List<(int Row, string TeamName, double TotalScore, Dictionary<int, int> RoundCounts)>();

            // ✅ Build list of teams from Team Standing sheet
            for (int r = 3; shtTeamStanding.Cells[r, TS.Team]?.Value != null; r++)
            {
                string teamName = shtTeamStanding.Cells[r, TS.Team].Value?.ToString()?.Trim() ?? "";
                if (string.IsNullOrWhiteSpace(teamName)) continue;

                double.TryParse(shtTeamStanding.Cells[r, TS.Score].Value?.ToString(), out double teamScore);

                // ✅ Aggregate all pilot round scores for this team (using IndividualRaw)
                var counts = new Dictionary<int, int>();

                for (int pr = 3; shtIndRaw.Cells[pr, IS.Team]?.Value != null; pr++)
                {
                    string pilotTeam = shtIndRaw.Cells[pr, IS.Team].Value?.ToString()?.Trim() ?? "";
                    if (!string.Equals(pilotTeam, teamName, StringComparison.OrdinalIgnoreCase))
                        continue;

                    // Count 0s, 1s, 2s... for each round
                    foreach (var col in IS.Rounds)
                    {
                        if (int.TryParse(shtIndRaw.Cells[pr, col].Value?.ToString(), out int val))
                        {
                            if (!counts.ContainsKey(val))
                                counts[val] = 0;
                            counts[val]++;
                        }
                    }
                }

                teams.Add((r, teamName, teamScore, counts));
            }

            // ✅ Sort visually by tie-break rules
            teams.Sort((a, b) => TeamTieBreaker.Compare(
                (a.TotalScore, a.RoundCounts),
                (b.TotalScore, b.RoundCounts)));

            // ✅ Assign rank numbers: same total score → same rank
            int currentRank = 1;
            for (int i = 0; i < teams.Count; i++)
            {
                if (i > 0 && Math.Abs(teams[i].TotalScore - teams[i - 1].TotalScore) > 0.0001)
                    currentRank = i + 1;

                shtTeamStanding.Cells[teams[i].Row, TS.Rank].Value = currentRank;
            }
        }


        

        

        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

        public static class TeamTieBreaker
        {
            /// <summary>
            /// Compare two teams by total score (ascending), then by aggregated counts of 0s,1s,2s...
            /// </summary>
            public static int Compare(
                (double Score, Dictionary<int, int> RoundCounts) a,
                (double Score, Dictionary<int, int> RoundCounts) b)
            {
                int cmp = a.Score.CompareTo(b.Score); // lower = better
                if (cmp != 0) return cmp;

                for (int val = 0; val <= 15; val++)
                {
                    a.RoundCounts.TryGetValue(val, out int countA);
                    b.RoundCounts.TryGetValue(val, out int countB);

                    if (countA != countB)
                        return -countA.CompareTo(countB); // more 0s → better
                }

                return 0;
            }
        }

        private class RoundTieBreakerComparer : IComparer<int[]>
        {
            public int Compare(int[]? a, int[]? b)
            {
                if (a == null || b == null)
                    return 0;

                // Compare counts of 0s, 1s, 2s, etc.
                for (int v = 0; v <= 999; v++)
                {
                    int countA = a.Count(x => x == v);
                    int countB = b.Count(x => x == v);
                    if (countA != countB)
                        return -countA.CompareTo(countB); // more low scores → better
                }

                return 0;
            }
        }





    }

}
