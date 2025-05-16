using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace myFirst
{
    public class KnockoutResult
    {
        public bool Success { get; set; }
        public string Message { get; set; } = "";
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
        // 🧱 Static readonly column formatters
        private static readonly ISFormat IS = new();
        private static readonly FSFormat FS = new();
        private static readonly FOFormat FO = new();
        private static readonly PFormat Plts = new();
        private static readonly TSFormat TS = new();
        public Action? SaveWorkbookHook { get; set; }
        public Action? LoadAllDataHook { get; set; }

        // ✅ All constructor parameters are available as readonly fields

        // Example method that uses the fields and static formatters
        public bool IsKOPhaseReady(CheckBox chkKnockout)
        {
            if (!chkKnockout.Checked || shtTeamStanding == null)
                return false;

            const int ROUND_6 = 6;
            const int COLUMN_OFFSET = 2;
            var cell = shtTeamStanding.Cells[1, COLUMN_OFFSET + ROUND_6];
            return cell?.Value?.ToString()?.ToUpper() == "C";
        }


        public KnockoutResult ApplyKnockout(int cutoff)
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
                var qualified = GetQualifiedPilotIDs(cutoff);
                AddCategoryExceptions(qualified);

                ApplyDNQToSheet(shtIndStand, qualified);
                ApplyDNQToSheet(shtFStanding, qualified);
                ApplyDNQToSheet(shtJStanding, qualified);
                UpdateFlyingOrderAfterKO(qualified);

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



        private List<string> GetQualifiedPilotIDs(int topN)
        {
            var qualified = new List<string>();
            var allPilots = new List<(string id, int score)>();

            for (int r = 3; shtIndStand?.Cells[r, IS.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(shtIndStand, r, IS.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                if (int.TryParse(GetCellText(shtIndStand, r, IS.Score), out int score))
                    allPilots.Add((id, score));
            }

            var sorted = allPilots.OrderBy(p => p.score).ToList();
            int cutoffIndex = Math.Min(topN - 1, sorted.Count - 1);
            int cutoffScore = sorted[cutoffIndex].score;

            foreach (var (id, score) in sorted)
            {
                if (score <= cutoffScore && !qualified.Contains(id))
                    qualified.Add(id);
            }

            var teamMap = LoadTeamNameMap();
            var topTeams = GetTop6Teams();

            for (int r = 3; shtIndStand?.Cells[r, IS.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(shtIndStand, r, IS.PilotID);
                var abbr = GetCellText(shtIndStand, r, IS.Team);

                if (!string.IsNullOrWhiteSpace(id) &&
                    teamMap.TryGetValue(abbr, out string? fullName) &&
                    topTeams.Contains(fullName) &&
                    !qualified.Contains(id))
                {
                    qualified.Add(id);
                }
            }

            return qualified;
        }

        private void AddCategoryExceptions(List<string> qualified, int max = 6)
        {
            AddTopCategory(qualified, shtFStanding, max);
            AddTopCategory(qualified, shtJStanding, max);
        }

        private static void AddTopCategory(List<string> qualified, ExcelWorksheet sheet, int max)
        {
            int added = 0;
            for (int r = 3; sheet?.Cells[r, FS.PilotID]?.Value != null && added < max; r++)
            {
                var id = GetCellText(sheet, r, FS.PilotID);
                if (!string.IsNullOrWhiteSpace(id) && !qualified.Contains(id))
                {
                    qualified.Add(id);
                    added++;
                }
            }
        }

        private static void ApplyDNQToSheet(ExcelWorksheet sheet, List<string> qualified)
        {
            int Round7Col = IS.Score + 7;
            int Round8Col = IS.Score + 8;

            for (int r = 3; sheet?.Cells[r, IS.PilotID]?.Value != null; r++)
            {
                var id = GetCellText(sheet, r, IS.PilotID);
                if (string.IsNullOrWhiteSpace(id)) continue;

                for (int col = Round7Col; col <= Round8Col; col++)
                {
                    if (!qualified.Contains(id))
                    {
                        sheet.Cells[r, col].Value = "DNQ";
                    }
                    else if (sheet.Cells[r, col].Value?.ToString() == "DNQ")
                    {
                        sheet.Cells[r, col].Value = null;
                    }
                }
            }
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

        private Dictionary<string, string> LoadTeamNameMap()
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

        public HashSet<string> GetTop6Teams()
        {
            var teamScores = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int r = 3; shtTeamStanding?.Cells[r, TS.Team]?.Value != null; r++)
            {
                var team = GetCellText(shtTeamStanding, r, TS.Team);
                if (string.IsNullOrWhiteSpace(team) || team.StartsWith("Indiv")) continue;

                if (int.TryParse(GetCellText(shtTeamStanding, r, TS.Score), out int score))
                    teamScores[team] = score;
            }

            return teamScores
                .OrderBy(t => t.Value)
                .Take(6)
                .Select(t => t.Key)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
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

        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

      
    }
    
}
