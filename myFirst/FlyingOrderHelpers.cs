using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace myFirst
{
    public static class FlyingOrderHelpers
    {
        private static readonly TFormat Teams = new();
        private static readonly PFormat Plts = new();
        private static readonly TSFormat TS = new();
        private static readonly ISFormat IS = new();
        private static readonly FOFormat FO = new();
        private static readonly FSFormat FS = new();
        private static readonly JSFormat JS = new();
        private static readonly MSFormat MS = new();

        public static List<Country> LoadCountries(ExcelWorksheet sheet)
        {
            var countries = new List<Country>();
            int r = 3;
            while (sheet.Cells[r, Teams.Name].Value != null)
            {
                countries.Add(new Country
                {
                    Name = sheet.Cells[r, Teams.Name].GetValue<string>() ?? "",
                    Draw = sheet.Cells[r, Teams.Drawn].GetValue<int>(),
                    TeamSize = sheet.Cells[r, Teams.TSize].GetValue<int>()
                });
                r++;
            }
            return countries;
        }

        public static List<Pilots> LoadPilots(ExcelWorksheet sheet)
        {
            var pilots = new List<Pilots>();
            int r = 3;
            while (sheet.Cells[r, Plts.PilotID].Value != null)
            {
                pilots.Add(new Pilots
                {
                    Name = sheet.Cells[r, Plts.Name].GetValue<string>(),
                    Team = sheet.Cells[r, Plts.Team].GetValue<string>(),
                    Drawn = sheet.Cells[r, Plts.DrawNo].Value.ToString(),
                    Nation = sheet.Cells[r, Plts.Nation].GetValue<string>(),
                    TeamPos = sheet.Cells[r, Plts.TPos].GetValue<int>(),
                    Gender = sheet.Cells[r, Plts.Gender].GetValue<string>(),
                    Junior = sheet.Cells[r, Plts.Junior].GetValue<string>(),
                    Master = sheet.Cells[r, Plts.Master].GetValue<string>()
                });
                r++;
            }
            return pilots;
        }

        public static List<Pilots> GenerateFlyingOrderByCountry(List<Country> countries, List<Pilots> pilots, int maxTeamSize)
        {
            var result = new List<Pilots>();
            for (int i = 0; i < maxTeamSize; i++)
            {
                foreach (var country in countries)
                {
                    if (i < country.TeamSize)
                    {
                        var matchingPilots = pilots
                            .Where(p => p.Team == country.Name)
                            .OrderBy(p => p.TeamPos)
                            .ToList();

                        if (i < matchingPilots.Count)
                        {
                            result.Add(matchingPilots[i]);
                        }
                    }
                }
            }
            return result;
        }
        //private List<Pilots> LoadPilots(int startRow)
        //{
        //    var pilots = new List<Pilots>();
        //    int r = startRow;
        //
        //    while (shtPilots?.Cells[r, Plts.Name]?.Value != null)
        //    {
        //        pilots.Add(new Pilots
        //        {
        //            Name = shtPilots.Cells[r, Plts.Name].Value.ToString(),
        //            Team = shtPilots.Cells[r, Plts.Team].Value.ToString(),
       //             Drawn = shtPilots.Cells[r, Plts.DrawNo].Value.ToString(),
       //             Gender = shtPilots.Cells[r, Plts.Gender].Value.ToString(),
       //             Junior = shtPilots.Cells[r, Plts.Junior].Value.ToString(),
       //             Master = shtPilots.Cells[r, Plts.Master].Value.ToString(),
       //             Nation = shtPilots.Cells[r, Plts.Nation].Value.ToString(),
       //             TeamPos = Convert.ToInt32(shtPilots.Cells[r, Plts.TPos]?.Value ?? 0)
       //         });
       //         r++;
       //     }
       //     return pilots;
        //}
        public static void UpdateFlyingOrderSheet(List<Pilots> pilots, ExcelWorksheet shtFlyingOrder)
        {
            for (int i = 0; i < pilots.Count; i++)
            {
                UpdateSheet(i + 3, pilots[i], i + 1, shtFlyingOrder);
            }
        }
        public static bool ConfirmFlyingOrderRecalculation(string mode)
        {
            var result = MessageBox.Show(
                $"You are about to re-calculate the flying order {mode}! Do you wish to continue?",
                "Warning",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            return result == DialogResult.Yes;
        }

        public static void UpdateTeamStanding(List<Country> countries, ExcelWorksheet sht)
        {
            if (sht == null) return;

            for (int i = 0; i < countries.Count; i++)
            {
                if (!(countries[i].Name ?? "").StartsWith("Indi"))
                {
                    sht.Cells[i + 3, TS.Rank].Value = i + 1;
                    sht.Cells[i + 3, TS.Team].Value = countries[i].Name;
                }
            }
        }


        public static void UpdateIndividualStandings(List<Pilots> pilots, ExcelWorksheet shtIndStand)
        {
            if (shtIndStand == null) return;

            const int StartRow = 3;
            for (int i = 0; i < pilots.Count; i++)
            {
                shtIndStand.Cells[i + StartRow, 1].Value = i + 1; // Ranking
                shtIndStand.Cells[i + StartRow, IS.PilotID].Value = pilots[i].Drawn;
                shtIndStand.Cells[i + StartRow, IS.Name].Value = pilots[i].Name;
                shtIndStand.Cells[i + StartRow, IS.Team].Value = pilots[i].Team;
                shtIndStand.Cells[i + StartRow, IS.Nation].Value = pilots[i].Nation;
                shtIndStand.Cells[i + StartRow, IS.Gender].Value = pilots[i].Gender;
                shtIndStand.Cells[i + StartRow, IS.Junior].Value = pilots[i].Junior;
                shtIndStand.Cells[i + StartRow, IS.Master].Value = pilots[i].Master;
            }
        }

        public static void UpdateSheet(int row, Pilots pilot, int index, ExcelWorksheet shtFlyingOrder)
        {
            if (shtFlyingOrder == null) return; // Ensure the sheet is not null

            // Update the cells in the sheet for the given row
            shtFlyingOrder.Cells[row, FO.PilotID].Value = index; // Pilot ID
            shtFlyingOrder.Cells[row, FO.Name].Value = pilot.Name; // Pilot Name
            shtFlyingOrder.Cells[row, FO.Team].Value = pilot.Team; // Pilot Team
            shtFlyingOrder.Cells[row, FO.Nation].Value = pilot.Nation; // Nation
            shtFlyingOrder.Cells[row, FO.Position].Value = pilot.TeamPos; // Team Position
            shtFlyingOrder.Cells[row, FO.Gender].Value = pilot.Gender; // Gender
            shtFlyingOrder.Cells[row, FO.Junior].Value = pilot.Junior; // Junior status
            shtFlyingOrder.Cells[row, FO.Master].Value = pilot.Master; // Master status
        }
        public static void UpdateTeamSheet(int startRow, ExcelWorksheet shtCountry, ExcelWorksheet shtTeamStanding)
        {
            int row = startRow;

            // Iterate through the team sheet and update standings
            for (int r = startRow; shtCountry?.Cells[r, Teams.Name]?.Value != null; r++)
            {
                int teamSize = Convert.ToInt32(shtCountry.Cells[r, Teams.TSize]?.Value ?? 0);

                // Only include teams with a valid size
                if (teamSize > 0 && shtTeamStanding != null)
                {
                    shtTeamStanding.Cells[row, 1].Value = row - (startRow - 1); // Index in TeamStanding sheet
                    shtTeamStanding.Cells[row, TS.Team].Value = shtCountry.Cells[r, Teams.Name].Value;
                    row++;
                }
            }
        }
        public static void UpdateSpecialStandings(List<Pilots> pilots, ExcelWorksheet shtFStanding, ExcelWorksheet shtJStanding, ExcelWorksheet shtMStanding)
        {
            UpdateGenderStanding(pilots, "F", shtFStanding);
            UpdateJuniorStanding(pilots, shtJStanding);
            UpdateMasterStanding(pilots, shtMStanding);
        }
        public static void UpdateGenderStanding(List<Pilots> pilots, string gender, ExcelWorksheet shtFStanding)
        {
            if (shtFStanding == null) return;

            int row = 3; // Starting row for the sheet
            for (int i = 0; i < pilots.Count; i++)
            {
                if (pilots[i].Gender == gender)
                {
                    shtFStanding.Cells[row, 1].Value = row - 2; // Sequential number
                    shtFStanding.Cells[row, FS.PilotID].Value = i + 1; // Index as Pilot ID
                    shtFStanding.Cells[row, FS.Name].Value = pilots[i].Name;
                    shtFStanding.Cells[row, FS.Team].Value = pilots[i].Team;
                    row++;
                }
            }
        }
        public static void UpdateJuniorStanding(List<Pilots> pilots, ExcelWorksheet shtJStanding)
        {
            if (shtJStanding == null) return;

            int row = 3; // Starting row for the sheet
            foreach (var pilot in pilots.Where(p => p.Junior == "Y"))
            {
                shtJStanding.Cells[row, 1].Value = row - 2; // Sequential number
                shtJStanding.Cells[row, JS.PilotID].Value = pilots.IndexOf(pilot) + 1; // Index as Pilot ID
                shtJStanding.Cells[row, JS.Name].Value = pilot.Name;
                shtJStanding.Cells[row, JS.Team].Value = pilot.Team;
                row++;
            }
        }
        public static void UpdateMasterStanding(List<Pilots> pilots, ExcelWorksheet shtMStanding)
        {
            if (shtMStanding == null) return;

            int row = 3; // Starting row for the sheet
            foreach (var pilot in pilots.Where(p => p.Master == "Y"))
            {
                shtMStanding.Cells[row, 1].Value = row - 2; // Sequential number
                shtMStanding.Cells[row, MS.PilotID].Value = pilots.IndexOf(pilot) + 1; // Index as Pilot ID
                shtMStanding.Cells[row, MS.Name].Value = pilot.Name;
                shtMStanding.Cells[row, MS.Team].Value = pilot.Team;
                row++;
            }
        }
    }
}
