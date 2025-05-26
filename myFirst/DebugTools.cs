using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using static myFirst.MainForm;

namespace myFirst
{
    public static class DebugTools
    {
        public static void RecalculateTeamScoresFromIndividualStanding(
    ExcelWorksheet individualSheet,
    ExcelWorksheet teamSheet,
    Dictionary<string, string> teamNameMap,
    int maxRounds,
    int maxScorePerRound,
    int numToScore,
    IStandingFormat individualFormat,
    TSFormat teamFormat)
        {
            // 1. Collect round scores by full team name
            var tempRoundScores = new Dictionary<(string team, int roundIdx), List<int>>();

            for (int r = 3; individualSheet.Cells[r, individualFormat.Team]?.Value != null; r++)
            {
                string teamAbbr = individualSheet.Cells[r, individualFormat.Team]?.Text?.Trim() ?? "";
                if (!teamNameMap.TryGetValue(teamAbbr, out string fullTeamName)) continue;

                for (int roundIdx = 0; roundIdx < maxRounds; roundIdx++)
                {
                    int col = individualFormat.Rounds[roundIdx];
                    var cellValue = individualSheet.Cells[r, col]?.Value;

                    if (cellValue == null || cellValue.ToString() == "DNQ") continue;

                    if (int.TryParse(cellValue.ToString(), out int score))
                    {
                        var key = (fullTeamName, roundIdx);
                        if (!tempRoundScores.TryGetValue(key, out List<int>? scores))
                        {
                            scores = new List<int>();
                            tempRoundScores[key] = scores;
                        }

                        scores.Add(score);
                    }
                }
            }

            // 2. Calculate round scores per team with padding
            var teamRoundScores = new Dictionary<string, int[]>();

            foreach (var (key, scores) in tempRoundScores)
            {
                string team = key.team;
                int roundIdx = key.roundIdx;

                scores.Sort(); // Ascending = lowest scores
                int count = Math.Min(scores.Count, numToScore);
                int sum = scores.Take(count).Sum();
                sum += (numToScore - count) * maxScorePerRound;

                if (!teamRoundScores.ContainsKey(team))
                    teamRoundScores[team] = new int[maxRounds];

                teamRoundScores[team][roundIdx] = sum;
            }

            // 3. Write scores to TeamStanding sheet
            for (int r = 3; teamSheet.Cells[r, teamFormat.Team]?.Value != null; r++)
            {
                string sheetTeam = teamSheet.Cells[r, teamFormat.Team]?.Text?.Trim() ?? "";
                if (!teamRoundScores.TryGetValue(sheetTeam, out int[]? roundScores)) continue;

                int total = 0;
                for (int i = 0; i < roundScores.Length; i++)
                {
                    int col = teamFormat.Rounds[i];
                    teamSheet.Cells[r, col].Value = roundScores[i];
                    total += roundScores[i];
                }

                teamSheet.Cells[r, teamFormat.Score].Value = total;
            }
        }

        private static readonly Dictionary<(string team, int roundIdx), List<int>> tempRoundScores = new();

        public static int UpdateFemaleStandingFromIndividual(
     ExcelWorksheet individualSheet,
     ExcelWorksheet femaleSheet,
     ISFormat sourceFormat,
     FSFormat targetFormat)
        {
            int targetRow = 3;

            // 1. Clear existing data in Female sheet
            for (int r = 3; r < 1000; r++)
            {
                if (femaleSheet.Cells[r, targetFormat.PilotID].Value == null)
                    break;

                for (int c = targetFormat.PilotID; c <= targetFormat.Rounds.Last(); c++)
                    femaleSheet.Cells[r, c].Clear();
            }

            // 2. Copy all female pilots from Individual sheet
            for (int r = 3; individualSheet.Cells[r, sourceFormat.PilotID]?.Value != null; r++)
            {
                string gender = individualSheet.Cells[r, ISFormat.Gender]?.Text?.Trim().ToUpperInvariant() ?? "";

                if (gender == "F" || gender == "FEMALE")
                {
                    // Basic fields
                    femaleSheet.Cells[targetRow, targetFormat.Rank].Value = individualSheet.Cells[r, sourceFormat.Rank].Value;
                    femaleSheet.Cells[targetRow, targetFormat.PilotID].Value = individualSheet.Cells[r, sourceFormat.PilotID].Value;
                    femaleSheet.Cells[targetRow, targetFormat.Name].Value = individualSheet.Cells[r, sourceFormat.Name].Value;
                    femaleSheet.Cells[targetRow, targetFormat.Team].Value = individualSheet.Cells[r, sourceFormat.Team].Value;
                    femaleSheet.Cells[targetRow, targetFormat.Score].Value = individualSheet.Cells[r, sourceFormat.Score].Value;

                    // Round scores
                    for (int i = 0; i < targetFormat.Rounds.Count; i++)
                    {
                        int sourceCol = sourceFormat.Rounds[i];
                        int targetCol = targetFormat.Rounds[i];

                        femaleSheet.Cells[targetRow, targetCol].Value = individualSheet.Cells[r, sourceCol].Value;
                    }

                    targetRow++;
                }
            }

            return targetRow - 3; // Number of rows written
        }





        public static int UpdateJuniorStandingFromIndividual(
    ExcelWorksheet individualSheet,
    ExcelWorksheet juniorSheet,
    ISFormat sourceFormat,
    JSFormat targetFormat)
        {
            int targetRow = 3;

            // 1. Clear existing data in Junior sheet
            for (int r = 3; r < 1000; r++)
            {
                if (juniorSheet.Cells[r, targetFormat.PilotID].Value == null)
                    break;

                for (int c = targetFormat.PilotID; c <= targetFormat.Rounds.Last(); c++)
                    juniorSheet.Cells[r, c].Clear();
            }

            // 2. Copy junior pilots from Individual sheet
            for (int r = 3; individualSheet.Cells[r, sourceFormat.PilotID]?.Value != null; r++)
            {
                string juniorFlag = individualSheet.Cells[r, ISFormat.Junior]?.Text?.Trim().ToUpperInvariant() ?? "";

                if (juniorFlag == "Y" || juniorFlag == "YES")
                {
                    // Basic fields
                    juniorSheet.Cells[targetRow, targetFormat.Rank].Value = individualSheet.Cells[r, sourceFormat.Rank].Value;
                    juniorSheet.Cells[targetRow, targetFormat.PilotID].Value = individualSheet.Cells[r, sourceFormat.PilotID].Value;
                    juniorSheet.Cells[targetRow, targetFormat.Name].Value = individualSheet.Cells[r, sourceFormat.Name].Value;
                    juniorSheet.Cells[targetRow, targetFormat.Team].Value = individualSheet.Cells[r, sourceFormat.Team].Value;
                    juniorSheet.Cells[targetRow, targetFormat.Score].Value = individualSheet.Cells[r, sourceFormat.Score].Value;

                    // Round scores
                    for (int i = 0; i < targetFormat.Rounds.Count; i++)
                    {
                        int sourceCol = sourceFormat.Rounds[i];
                        int targetCol = targetFormat.Rounds[i];
                        juniorSheet.Cells[targetRow, targetCol].Value = individualSheet.Cells[r, sourceCol].Value;
                    }

                    targetRow++;
                }
            }

            return targetRow - 3;
        }



    }
}
