using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace myFirst
{
    internal class CIVLReports
    {
        private static readonly PFormat Plts = new();
        private static readonly CIVLShortOverall CO = new();
        private static readonly ISFormat IS = new();
        public static void ExportCIVLOverallToFile(ExcelWorksheet shtIndStand, ExcelWorksheet shtPilots, int round, string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                System.Windows.Forms.MessageBox.Show("Required sheets missing.", "Error", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return;
            }

            //var CO = new COFormat();
            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                var score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                list.Add(new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score)
                });

                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            string outPath = Path.Combine(compFolder, $"CIVLOverallR{round}.xlsx");

            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add("Worksheet");

            // Write headers
            sheet.Cells[1, CO.Rank].Value = "Rank";
            sheet.Cells[1, CO.PilotID].Value = "PilotNumber";
            sheet.Cells[1, CO.Score].Value = "Score";
            sheet.Cells[1, CO.FName].Value = "FirstName";
            sheet.Cells[1, CO.LName].Value = "LastName";
            sheet.Cells[1, CO.Nation].Value = "Nation";
            sheet.Cells[1, CO.Gender].Value = "Gender";
            sheet.Cells[1, CO.Glider].Value = "Glider";
            sheet.Cells[1, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[1, CO.CIVLId].Value = "CIVLid";

            // Write data
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // Tie: same display rank
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, CO.Rank].Value = displayRank;
                sheet.Cells[row, CO.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, CO.Score].Value = pilot.Score;
                sheet.Cells[row, CO.FName].Value = pilot.FirstName;
                sheet.Cells[row, CO.LName].Value = pilot.LastName;
                sheet.Cells[row, CO.Nation].Value = pilot.Nation;
                sheet.Cells[row, CO.Gender].Value = pilot.Gender;
                sheet.Cells[row, CO.Glider].Value = pilot.Glider;
                sheet.Cells[row, CO.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, CO.CIVLId].Value = pilot.CIVLid;

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            pkg.SaveAs(new FileInfo(outPath));
        }

        private static int FindPilotRowInSheet(int pilotID, ExcelWorksheet sht)
        {
            for (int r = 3; sht.Cells[r, Plts.PilotID]?.Value != null; r++)
            {
                if (int.TryParse(sht.Cells[r, Plts.PilotID].Value.ToString(), out int val) && val == pilotID)
                    return r;
            }
            return 0;
        }
        public static void ExportCIVLOverallFemaleToFile(ExcelWorksheet shtIndStand, ExcelWorksheet shtPilots, int round, string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                System.Windows.Forms.MessageBox.Show("Required sheets missing.", "Error", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return;
            }

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString();
                if (!string.Equals(gender, "F", StringComparison.OrdinalIgnoreCase))
                {
                    r++;
                    continue; // skip non-female
                }

                var score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                list.Add(new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = gender,
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score)
                });

                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            string outPath = Path.Combine(compFolder, $"CIVLOverallFemaleR{round}.xlsx");

            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Female");

            // Write headers
            sheet.Cells[1, CO.Rank].Value = "Rank";
            sheet.Cells[1, CO.PilotID].Value = "PilotNumber";
            sheet.Cells[1, CO.Score].Value = "Score";
            sheet.Cells[1, CO.FName].Value = "FirstName";
            sheet.Cells[1, CO.LName].Value = "LastName";
            sheet.Cells[1, CO.Nation].Value = "Nation";
            sheet.Cells[1, CO.Gender].Value = "Gender";
            sheet.Cells[1, CO.Glider].Value = "Glider";
            sheet.Cells[1, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[1, CO.CIVLId].Value = "CIVLid";

            // Write data
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // Tie: same display rank
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, CO.Rank].Value = displayRank;
                sheet.Cells[row, CO.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, CO.Score].Value = pilot.Score;
                sheet.Cells[row, CO.FName].Value = pilot.FirstName;
                sheet.Cells[row, CO.LName].Value = pilot.LastName;
                sheet.Cells[row, CO.Nation].Value = pilot.Nation;
                sheet.Cells[row, CO.Gender].Value = pilot.Gender;
                sheet.Cells[row, CO.Glider].Value = pilot.Glider;
                sheet.Cells[row, CO.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, CO.CIVLId].Value = pilot.CIVLid;

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }
        public static void ExportCIVLOverallJuniorToFile(ExcelWorksheet shtIndStand, ExcelWorksheet shtPilots, int round, string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? juniorFlag = shtPilots.Cells[pRow, Plts.Junior]?.Value?.ToString();
                if (!string.Equals(juniorFlag, "Y", StringComparison.OrdinalIgnoreCase))
                {
                    r++;
                    continue; // not a junior
                }

                var score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                list.Add(new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score)
                });

                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();
            string outPath = Path.Combine(compFolder, $"CIVLOverallJuniorR{round}.xlsx");

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Junior");

            // Headers
            sheet.Cells[1, CO.Rank].Value = "Rank";
            sheet.Cells[1, CO.PilotID].Value = "PilotNumber";
            sheet.Cells[1, CO.Score].Value = "Score";
            sheet.Cells[1, CO.FName].Value = "FirstName";
            sheet.Cells[1, CO.LName].Value = "LastName";
            sheet.Cells[1, CO.Nation].Value = "Nation";
            sheet.Cells[1, CO.Gender].Value = "Gender";
            sheet.Cells[1, CO.Glider].Value = "Glider";
            sheet.Cells[1, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[1, CO.CIVLId].Value = "CIVLid";

            // Data
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, CO.Rank].Value = displayRank;
                sheet.Cells[row, CO.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, CO.Score].Value = pilot.Score;
                sheet.Cells[row, CO.FName].Value = pilot.FirstName;
                sheet.Cells[row, CO.LName].Value = pilot.LastName;
                sheet.Cells[row, CO.Nation].Value = pilot.Nation;
                sheet.Cells[row, CO.Gender].Value = pilot.Gender;
                sheet.Cells[row, CO.Glider].Value = pilot.Glider;
                sheet.Cells[row, CO.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, CO.CIVLId].Value = pilot.CIVLid;

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }
        public static void ExportCIVLOverallMasterToFile(ExcelWorksheet shtIndStand, ExcelWorksheet shtPilots, int round, string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? masterFlag = shtPilots.Cells[pRow, Plts.Master]?.Value?.ToString();
                if (!string.Equals(masterFlag, "Y", StringComparison.OrdinalIgnoreCase))
                {
                    r++;
                    continue; // not a master
                }

                var score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                list.Add(new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score)
                });

                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();
            string outPath = Path.Combine(compFolder, $"CIVLOverallMasterR{round}.xlsx");

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Master");

            // Headers
            sheet.Cells[1, CO.Rank].Value = "Rank";
            sheet.Cells[1, CO.PilotID].Value = "PilotNumber";
            sheet.Cells[1, CO.Score].Value = "Score";
            sheet.Cells[1, CO.FName].Value = "FirstName";
            sheet.Cells[1, CO.LName].Value = "LastName";
            sheet.Cells[1, CO.Nation].Value = "Nation";
            sheet.Cells[1, CO.Gender].Value = "Gender";
            sheet.Cells[1, CO.Glider].Value = "Glider";
            sheet.Cells[1, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[1, CO.CIVLId].Value = "CIVLid";

            // Data
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, CO.Rank].Value = displayRank;
                sheet.Cells[row, CO.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, CO.Score].Value = pilot.Score;
                sheet.Cells[row, CO.FName].Value = pilot.FirstName;
                sheet.Cells[row, CO.LName].Value = pilot.LastName;
                sheet.Cells[row, CO.Nation].Value = pilot.Nation;
                sheet.Cells[row, CO.Gender].Value = pilot.Gender;
                sheet.Cells[row, CO.Glider].Value = pilot.Glider;
                sheet.Cells[row, CO.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, CO.CIVLId].Value = pilot.CIVLid;

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));
        }
        public static void ExportCIVLOverallLongToFile(ExcelWorksheet shtIndStand, ExcelWorksheet shtPilots, int round, string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                var score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                var pilot = new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score),
                    RoundScores = IS.Rounds
                        .Take(round)
                        .Select(col => shtIndStand.Cells[r, col]?.Value)
                        .ToArray()
                };

                list.Add(pilot);
                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();
            string outPath = Path.Combine(compFolder, $"CIVLOverallLongR{round}.xlsx");

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Long");

            var LF = new CIVLLongFormat();

            // Headers
            sheet.Cells[1, LF.Rank].Value = "Rank";
            sheet.Cells[1, LF.PilotID].Value = "PilotNumber";
            sheet.Cells[1, LF.FName].Value = "FirstName";
            sheet.Cells[1, LF.LName].Value = "LastName";
            sheet.Cells[1, LF.Nation].Value = "Nation";
            sheet.Cells[1, LF.Gender].Value = "Gender";
            sheet.Cells[1, LF.Glider].Value = "Glider";
            sheet.Cells[1, LF.Sponsor].Value = "Sponsor";
            sheet.Cells[1, LF.CIVLId].Value = "CIVLId";
            sheet.Cells[1, LF.Score].Value = "Score";

            // Round headers
            for (int i = 1; i <= round && i <= 12; i++)
            {
                int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                if (colIndex > 0)
                    sheet.Cells[1, colIndex].Value = $"R{i}";
            }

            // Data rows
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, LF.Rank].Value = displayRank;
                sheet.Cells[row, LF.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, LF.FName].Value = pilot.FirstName;
                sheet.Cells[row, LF.LName].Value = pilot.LastName;
                sheet.Cells[row, LF.Nation].Value = pilot.Nation;
                sheet.Cells[row, LF.Gender].Value = pilot.Gender;
                sheet.Cells[row, LF.Glider].Value = pilot.Glider;
                sheet.Cells[row, LF.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, LF.CIVLId].Value = pilot.CIVLid;
                sheet.Cells[row, LF.Score].Value = pilot.Score;

                for (int i = 1; i <= round && i <= 12; i++)
                {
                    int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                    if (colIndex > 0 && i - 1 < pilot.RoundScores?.Length)
                        sheet.Cells[row, colIndex].Value = pilot.RoundScores[i - 1];
                }

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }
        public static void ExportCIVLTeamOverallDetailedToFile(
    ExcelWorksheet shtIndStand,
    ExcelWorksheet shtPilots,
    int round,
    string compFolder,
    int teamSize = 3)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var teamPilotMap = new Dictionary<string, List<(int PilotID, double Score, string[] PilotInfo)>>();

            int r = 3;
            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);
                string? nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString()?.Trim();

                if (string.IsNullOrEmpty(nation))
                {
                    r++;
                    continue;
                }

                double score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                string[] pilotData =
                {
            shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString() ?? "",
            shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString() ?? "",
            nation,
            shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString() ?? "",
            shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString() ?? "",
            shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString() ?? "",
            shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString() ?? "",
            pilotID.ToString(),
            score.ToString()
        };

                if (!teamPilotMap.ContainsKey(nation))
                    teamPilotMap[nation] = new List<(int, double, string[])>();

                teamPilotMap[nation].Add((pilotID, score, pilotData));
                r++;
            }

            // Build team rankings
            var teamList = teamPilotMap.Select(kvp =>
            {
                var sortedScores = kvp.Value
                    .Select(p => p.Score)
                    .OrderBy(s => s)
                    .Take(teamSize)
                    .Sum();

                return new
                {
                    TeamName = kvp.Key,
                    Pilots = kvp.Value.OrderBy(p => p.Score).ToList(),
                    TotalScore = sortedScores
                };
            })
            .OrderBy(t => t.TotalScore)
            .ToList();

            string outPath = Path.Combine(compFolder, $"CIVLTeamOverallR{round}.xlsx");
            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Teams");

            // Header row
            string[] headers = {
        "Rank", "Nation/Team", "Number", "First Name", "Last Name", "Nat",
        "Gender", "Glider", "Sponsor", "CIVL ID", "Score", "T1"
    };
            for (int i = 0; i < headers.Length; i++)
                sheet.Cells[1, i + 1].Value = headers[i];

            // Data rows
            int row = 2;
            int teamRank = 1;
            foreach (var team in teamList)
            {
                bool isFirstPilot = true;
                foreach (var pilot in team.Pilots)
                {
                    int col = 1;

                    sheet.Cells[row, col++].Value = isFirstPilot ? teamRank : null;
                    sheet.Cells[row, col++].Value = isFirstPilot ? team.TeamName : null;

                    string[] p = pilot.PilotInfo;
                    sheet.Cells[row, col++].Value = p[7];  // Number
                    sheet.Cells[row, col++].Value = p[0];  // First Name
                    sheet.Cells[row, col++].Value = p[1];  // Last Name
                    sheet.Cells[row, col++].Value = p[2];  // Nat
                    sheet.Cells[row, col++].Value = p[3];  // Gender
                    sheet.Cells[row, col++].Value = p[4];  // Glider
                    sheet.Cells[row, col++].Value = p[5];  // Sponsor
                    sheet.Cells[row, col++].Value = p[6];  // CIVL ID
                    sheet.Cells[row, col++].Value = pilot.Score;
                    sheet.Cells[row, col++].Value = isFirstPilot ? team.TotalScore : null;

                    row++;
                    isFirstPilot = false;
                }
                teamRank++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }
        public static void ExportCIVLTeamOverallFinalFormat(
    ExcelWorksheet shtIndStand,
    ExcelWorksheet shtPilots,
    int round,
    string compFolder,
    int teamSize = 3)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var teamToPilots = new Dictionary<string, List<(double Score, Dictionary<string, object?> Info, double[] Rounds)>>();

            int r = 3;
            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? team = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString()?.Trim();
                if (string.IsNullOrEmpty(team)) { r++; continue; }

                double score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                var roundScores = IS.Rounds.Take(round)
                    .Select(col => double.TryParse(shtIndStand.Cells[r, col]?.Value?.ToString(), out double val) ? val : double.MaxValue)
                    .ToArray();

                var pilotInfo = new Dictionary<string, object?>
                {
                    ["Number"] = pilotID,
                    ["FirstName"] = shtPilots.Cells[pRow, Plts.FName]?.Value,
                    ["LastName"] = shtPilots.Cells[pRow, Plts.LName]?.Value,
                    ["Nat"] = team,
                    ["Gender"] = shtPilots.Cells[pRow, Plts.Gender]?.Value,
                    ["Glider"] = shtPilots.Cells[pRow, Plts.ParaModel]?.Value,
                    ["Sponsor"] = shtPilots.Cells[pRow, Plts.Sponsor]?.Value,
                    ["CIVLID"] = shtPilots.Cells[pRow, Plts.CIVLId]?.Value
                };

                if (!teamToPilots.ContainsKey(team))
                    teamToPilots[team] = new();

                teamToPilots[team].Add((score, pilotInfo, roundScores));
                r++;
            }

            // Rank teams by total of best N scores
            var teamList = teamToPilots
                .Select(kvp =>
                {
                    double total = kvp.Value.Select(p => p.Score).OrderBy(s => s).Take(teamSize).Sum();
                    return new
                    {
                        Team = kvp.Key,
                        Pilots = kvp.Value.OrderBy(p => p.Score).ToList(),
                        TotalScore = total
                    };
                })
                .OrderBy(t => t.TotalScore)
                .ToList();

            string outPath = Path.Combine(compFolder, $"CIVLTeamOverallR{round}.xlsx");
            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_Teams");

            // Header row
            string[] baseHeaders = { "Rank", "Nation/Team", "Number", "First Name", "Last Name", "Nat", "Gender", "Glider", "Sponsor", "CIVL ID", "Score" };
            for (int i = 0; i < baseHeaders.Length; i++)
                sheet.Cells[1, i + 1].Value = baseHeaders[i];

            for (int i = 1; i <= round; i++)
                sheet.Cells[1, baseHeaders.Length + i].Value = $"T{i}";

            // Write data
            int row = 2;
            int teamRank = 1;
            foreach (var team in teamList)
            {
                bool first = true;
                foreach (var (score, info, rounds) in team.Pilots)
                {
                    int col = 1;
                    sheet.Cells[row, col++].Value = first ? teamRank : null;
                    sheet.Cells[row, col++].Value = first ? team.Team : null;
                    sheet.Cells[row, col++].Value = info["Number"];
                    sheet.Cells[row, col++].Value = info["FirstName"];
                    sheet.Cells[row, col++].Value = info["LastName"];
                    sheet.Cells[row, col++].Value = info["Nat"];
                    sheet.Cells[row, col++].Value = info["Gender"];
                    sheet.Cells[row, col++].Value = info["Glider"];
                    sheet.Cells[row, col++].Value = info["Sponsor"];
                    sheet.Cells[row, col++].Value = info["CIVLID"];
                    sheet.Cells[row, col++].Value = first ? team.TotalScore : null;

                    for (int i = 0; i < round; i++)
                        sheet.Cells[row, col++].Value = rounds[i];

                    row++;
                    first = false;
                }

                teamRank++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));
            
        }
        public static void ExportCIVLOverallLongFemaleToFile(   ExcelWorksheet shtIndStand,
                                                                ExcelWorksheet shtPilots,
                                                                int round,
                                                                string compFolder)
        {
            if (shtIndStand == null || shtPilots == null)
            {
                MessageBox.Show("Required sheets missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString();
                if (!string.Equals(gender, "F", StringComparison.OrdinalIgnoreCase))
                {
                    r++;
                    continue;
                }

                double score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                var roundScores = IS.Rounds.Take(round)
                    .Select(col => shtIndStand.Cells[r, col]?.Value)
                    .ToArray();

                var pilot = new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = gender,
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score),
                    RoundScores = roundScores
                };

                list.Add(pilot);
                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();
            string outPath = Path.Combine(compFolder, $"CIVLOverallLongFemaleR{round}.xlsx");

            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_LongFemale");

            var LF = new CIVLLongFormat();

            // Headers
            sheet.Cells[1, LF.Rank].Value = "Rank";
            sheet.Cells[1, LF.PilotID].Value = "PilotNumber";
            sheet.Cells[1, LF.FName].Value = "FirstName";
            sheet.Cells[1, LF.LName].Value = "LastName";
            sheet.Cells[1, LF.Nation].Value = "Nation";
            sheet.Cells[1, LF.Gender].Value = "Gender";
            sheet.Cells[1, LF.Glider].Value = "Glider";
            sheet.Cells[1, LF.Sponsor].Value = "Sponsor";
            sheet.Cells[1, LF.CIVLId].Value = "CIVLid";
            sheet.Cells[1, LF.Score].Value = "Score";

            for (int i = 1; i <= round && i <= 12; i++)
            {
                int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                if (colIndex > 0)
                    sheet.Cells[1, colIndex].Value = $"R{i}";
            }

            // Data
            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, LF.Rank].Value = displayRank;
                sheet.Cells[row, LF.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, LF.FName].Value = pilot.FirstName;
                sheet.Cells[row, LF.LName].Value = pilot.LastName;
                sheet.Cells[row, LF.Nation].Value = pilot.Nation;
                sheet.Cells[row, LF.Gender].Value = pilot.Gender;
                sheet.Cells[row, LF.Glider].Value = pilot.Glider;
                sheet.Cells[row, LF.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, LF.CIVLId].Value = pilot.CIVLid;
                sheet.Cells[row, LF.Score].Value = pilot.Score;

                for (int i = 1; i <= round && i <= 12; i++)
                {
                    int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                    if (colIndex > 0 && i - 1 < pilot.RoundScores?.Length)
                        sheet.Cells[row, colIndex].Value = pilot.RoundScores[i - 1];
                }

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }
        public static void ExportCIVLOverallLongJuniorToFile( ExcelWorksheet shtIndStand,
                                                                ExcelWorksheet shtPilots,
                                                                int round,
                                                                string compFolder)
        {
            ExportLongFilteredGroup(shtIndStand, shtPilots, round, compFolder, "Junior", "CIVLOverallLongJuniorR");
        }
        public static void ExportCIVLOverallLongMasterToFile(
                                                    ExcelWorksheet shtIndStand,
                                                    ExcelWorksheet shtPilots,
                                                    int round,
                                                    string compFolder)
        {
            ExportLongFilteredGroup(shtIndStand, shtPilots, round, compFolder, "Master", "CIVLOverallLongMasterR");
        }

        private static void ExportLongFilteredGroup(
    ExcelWorksheet shtIndStand,
    ExcelWorksheet shtPilots,
    int round,
    string compFolder,
    string groupField,      // "Junior" or "Master"
    string filePrefix)
        {
            var fieldMap = new Dictionary<string, int>
    {
        { "Junior", Plts.Junior },
        { "Master", Plts.Master }
    };

            if (!fieldMap.ContainsKey(groupField))
                throw new ArgumentException($"Unknown groupField '{groupField}'");

            var list = new List<CIVLOverall>();
            int r = 3;

            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                int pilotID = int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString(), out int pid) ? pid : 0;
                int pRow = FindPilotRowInSheet(pilotID, shtPilots);

                string? flag = shtPilots.Cells[pRow, fieldMap[groupField]]?.Value?.ToString();
                if (!string.Equals(flag, "Y", StringComparison.OrdinalIgnoreCase))
                {
                    r++;
                    continue;
                }


                double score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : double.MaxValue;

                var roundScores = IS.Rounds.Take(round)
                    .Select(col => shtIndStand.Cells[r, col]?.Value)
                    .ToArray();

                var pilot = new CIVLOverall
                {
                    PilotNumber = pilotID,
                    FirstName = shtPilots.Cells[pRow, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots.Cells[pRow, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots.Cells[pRow, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots.Cells[pRow, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots.Cells[pRow, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots.Cells[pRow, Plts.Sponsor]?.Value?.ToString(),
                    CIVLid = int.TryParse(shtPilots.Cells[pRow, Plts.CIVLId]?.Value?.ToString(), out int cid) ? cid : 0,
                    Score = (int)Math.Round(score),
                    RoundScores = roundScores
                };

                list.Add(pilot);
                r++;
            }

            var sorted = list.OrderBy(p => p.Score).ToList();
            string outPath = Path.Combine(compFolder, $"{filePrefix}{round}.xlsx");


            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");

            using var pkg = new ExcelPackage();
            var sheet = pkg.Workbook.Worksheets.Add($"R{round}_{groupField}");

            var LF = new CIVLLongFormat();

            sheet.Cells[1, LF.Rank].Value = "Rank";
            sheet.Cells[1, LF.PilotID].Value = "PilotNumber";
            sheet.Cells[1, LF.FName].Value = "FirstName";
            sheet.Cells[1, LF.LName].Value = "LastName";
            sheet.Cells[1, LF.Nation].Value = "Nation";
            sheet.Cells[1, LF.Gender].Value = "Gender";
            sheet.Cells[1, LF.Glider].Value = "Glider";
            sheet.Cells[1, LF.Sponsor].Value = "Sponsor";
            sheet.Cells[1, LF.CIVLId].Value = "CIVLid";
            sheet.Cells[1, LF.Score].Value = "Score";

            for (int i = 1; i <= round && i <= 12; i++)
            {
                int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                if (colIndex > 0)
                    sheet.Cells[1, colIndex].Value = $"R{i}";
            }

            int row = 2;
            int rank = 1;
            int displayRank = 1;
            double? prevScore = null;

            foreach (var pilot in sorted)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie
                }
                else
                {
                    displayRank = rank;
                }

                sheet.Cells[row, LF.Rank].Value = displayRank;
                sheet.Cells[row, LF.PilotID].Value = pilot.PilotNumber;
                sheet.Cells[row, LF.FName].Value = pilot.FirstName;
                sheet.Cells[row, LF.LName].Value = pilot.LastName;
                sheet.Cells[row, LF.Nation].Value = pilot.Nation;
                sheet.Cells[row, LF.Gender].Value = pilot.Gender;
                sheet.Cells[row, LF.Glider].Value = pilot.Glider;
                sheet.Cells[row, LF.Sponsor].Value = pilot.Sponsor;
                sheet.Cells[row, LF.CIVLId].Value = pilot.CIVLid;
                sheet.Cells[row, LF.Score].Value = pilot.Score;

                for (int i = 1; i <= round && i <= 12; i++)
                {
                    int colIndex = typeof(CIVLLongFormat).GetProperty($"R{i}")?.GetValue(LF) as int? ?? 0;
                    if (colIndex > 0 && i - 1 < pilot.RoundScores?.Length)
                        sheet.Cells[row, colIndex].Value = pilot.RoundScores[i - 1];
                }

                prevScore = pilot.Score;
                rank++;
                row++;
            }

            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
            pkg.SaveAs(new FileInfo(outPath));

        }



    }
}


