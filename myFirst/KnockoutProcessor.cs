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
        public ExcelWorksheet ShtPilots { get; set; } = default!;
        public ExcelWorksheet ShtTeamStanding { get; set; } = default!;

        public IStandingFormat IS { get; set; } = default!;
        public IStandingFormat FS { get; set; } = default!;
        public IStandingFormat JS { get; set; } = default!;
        public PFormat Plts { get; set; } = default!;
        public TSFormat TS { get; set; } = default!;

        public int TopCount { get; set; } = 40;
        public int CategoryCount { get; set; } = 6;
    }
    public class QualificationResult
    {
        public List<string> Overall { get; set; } = new();
        public List<string> Female { get; set; } = new();
        public List<string> Junior { get; set; } = new();

        public List<string> AllQualified =>
            Overall.Concat(Female).Concat(Junior).Distinct().ToList();
    }
    public class KnockoutProcessor(
        ExcelWorksheet shtIndStand,
        ExcelWorksheet shtFStanding,
        ExcelWorksheet shtJStanding,
        ExcelWorksheet shtTeamStanding,
        ExcelWorksheet shtFlyingOrder,
        ExcelWorksheet shtPilots,
        ExcelWorksheet shtCountry)
    {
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
                    ShtPilots = shtPilots,
                    ShtTeamStanding = shtTeamStanding,
                    IS = IS,
                    FS = FS,
                    JS = JS,
                    Plts = Plts,
                    TS = TS,
                    TopCount = cutoff,
                    CategoryCount = 6
                };

                // ✅ Step 1: Get qualified individual & category pilots
                var qualification = GetQualifiedPilotIDs(input);

                // ✅ Step 2: Get top 6 teams
                var topTeams = GetTop6Teams();

                // ✅ Step 3: Add team-only pilots not already in `qualification`
                var teamBonusIDs = GetPilotIDsFromTop6TeamsOnly(shtPilots, topTeams, qualification.AllQualified);

                // ✅ Step 4: Final flying order list
                var finalFlyingOrderList = qualification.AllQualified.Union(teamBonusIDs).Distinct().ToList();

                // ✅ Step 6: Apply DNQ to correct sheets
                ApplyDNQToSheet(shtIndStand, qualification.Overall, IS, round);
                ApplyDNQToSheet(shtFStanding, qualification.Female, FS, round);
                ApplyDNQToSheet(shtJStanding, qualification.Junior, JS, round);

                // ✅ Step 7: Mark non-top-6 teams DNQ
                ApplyDNQToTeams(topTeams, round);

                // ✅ Final hooks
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

        private List<string> GetPilotIDsFromTop6TeamsOnly(
    ExcelWorksheet pilotSheet,
    HashSet<string> topTeams,
    List<string> alreadyQualified)
        {
            var ids = new List<string>();
            var teamMap = LoadTeamNameMap(); // abbrev -> full name

            for (int r = 3; pilotSheet?.Cells[r, Plts.PilotID]?.Value != null; r++)
            {
                string id = GetCellText(pilotSheet, r, Plts.PilotID);
                string abbrev = GetCellText(pilotSheet, r, Plts.Team);

                if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(abbrev))
                    continue;

                // Convert abbreviation to full name
                if (teamMap.TryGetValue(abbrev, out string? fullName))
                {
                    if (topTeams.Contains(fullName) && !alreadyQualified.Contains(id))
                    {
                        ids.Add(id);
                    }
                }
            }

            return ids;
        }


        private static QualificationResult GetQualifiedPilotIDs(KnockoutInputs input)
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

            // Step 4: Get previously DNQ'd pilots
            var previouslyDNQ_Ind = GetPreviouslyDNQdPilotIDs(input.ShtIndStand, input.IS);
            var previouslyDNQ_F = GetPreviouslyDNQdPilotIDs(input.ShtFStanding, input.FS);
            var previouslyDNQ_J = GetPreviouslyDNQdPilotIDs(input.ShtJStanding, input.JS);

            var allPreviouslyDNQ = new HashSet<string>(
                previouslyDNQ_Ind
                .Union(previouslyDNQ_F)
                .Union(previouslyDNQ_J),
                StringComparer.OrdinalIgnoreCase
            );

            // Step 5: Apply category exceptions (team-qualified)
            var topTeams = new KnockoutProcessor(
                input.ShtIndStand, input.ShtFStanding, input.ShtJStanding,
                input.ShtTeamStanding, null!, input.ShtPilots, null!
            ).GetTop6Teams();

            AddCategoryExceptions(result.Female, input.ShtFStanding, input.FS, input.CategoryCount, previouslyDNQ_F.ToHashSet(), topTeams, input.ShtPilots, input.Plts);
            AddCategoryExceptions(result.Junior, input.ShtJStanding, input.JS, input.CategoryCount, previouslyDNQ_J.ToHashSet(), topTeams, input.ShtPilots, input.Plts);

            // Step 6: Enforce permanent DNQ rule
            result.Overall = result.Overall.Where(id => !allPreviouslyDNQ.Contains(id)).ToList();
            result.Female = result.Female.Where(id => !allPreviouslyDNQ.Contains(id)).ToList();
            result.Junior = result.Junior.Where(id => !allPreviouslyDNQ.Contains(id)).ToList();

            // Step 7: Guarantee top 6 Females and Juniors
            var topFemales = new KnockoutProcessor(
                input.ShtIndStand, input.ShtFStanding, input.ShtJStanding,
                input.ShtTeamStanding, null!, input.ShtPilots, null!
            ).GetTopNPilotIDs(input.FS, input.ShtFStanding, 6);

            var topJuniors = new KnockoutProcessor(
                input.ShtIndStand, input.ShtFStanding, input.ShtJStanding,
                input.ShtTeamStanding, null!, input.ShtPilots, null!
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

            // Take top N category pilots and include if team is valid or already qualified
            foreach (var (id, _, team) in scoredPilots.OrderBy(p => p.Score).Take(maxCategoryCount))
            {
                if (qualified.Contains(id)) continue;

                bool isOnTopTeam = !string.IsNullOrWhiteSpace(team) && topTeams.Contains(team);

                if (isOnTopTeam)
                {
                    qualified.Add(id);
                }
            }
        }


        private static void ApplyDNQToSheet(ExcelWorksheet sheet, List<string> qualified, IStandingFormat format, int round)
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

            int startCol = TS.Score + round;
            int endCol = TS.Score + round + 1;

            for (int r = 3; shtTeamStanding.Cells[r, TS.Team]?.Value != null; r++)
            {
                string team = GetCellText(shtTeamStanding, r, TS.Team);
                if (string.IsNullOrWhiteSpace(team)) continue;

                for (int col = startCol; col <= endCol; col++)
                {
                    if (!qualifiedTeams.Contains(team))
                        shtTeamStanding.Cells[r, col].Value = "DNQ";
                    else if (shtTeamStanding.Cells[r, col].Value?.ToString() == "DNQ")
                        shtTeamStanding.Cells[r, col].Value = null;
                }
            }
        }

        
        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

        
    }
    
}
