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
                    Nation = sheet.Cells[r, Teams.Nation].GetValue<string>() ?? "",
                    Draw = sheet.Cells[r, Teams.Drawn].GetValue<int>(),
                    TeamSize = sheet.Cells[r, Teams.TSize].GetValue<int>()
                });
                r++;
            }
            return countries;
        }

        public static List<Pilots> LoadPilots(ExcelWorksheet sheet, bool includeDrawn)
        {
            var pilots = new List<Pilots>();
            int r = 3;

            while (sheet.Cells[r, Plts.PilotID].Value != null)
            {
                var pilot = new Pilots
                {
                    Name = sheet.Cells[r, Plts.Name].GetValue<string>(),
                    Team = sheet.Cells[r, Plts.Team].GetValue<string>(),
                    Nation = sheet.Cells[r, Plts.Nation].GetValue<string>(),
                    TeamPos = sheet.Cells[r, Plts.TPos].GetValue<int>(),
                    Gender = sheet.Cells[r, Plts.Gender].GetValue<string>(),
                    Junior = sheet.Cells[r, Plts.Junior].GetValue<string>(),
                    Master = sheet.Cells[r, Plts.Master].GetValue<string>()
                };

                if (!includeDrawn)
                {
                    pilot.Drawn = sheet.Cells[r, Plts.DrawNo].Value?.ToString() ?? "";
                }

                pilots.Add(pilot);
                r++;
            }

            return pilots;
        }


        public static List<Pilots> GenerateFlyingOrderByCountry(
    List<Country> countries,
    List<Pilots> pilots,
    int maxTeamSize)
        {
            var result = new List<Pilots>();

            // Order countries by draw number
            var orderedCountries = countries.OrderBy(c => c.Draw).ToList();

            int drawIndex = 1;

            for (int pos = 1; pos <= maxTeamSize; pos++)
            {
                foreach (var country in orderedCountries)
                {
                    if (country.TeamSize >= pos)
                    {
                        var pilot = pilots.FirstOrDefault(p =>
                            p.Team == country.Nation &&
                            p.TeamPos == pos);

                        if (pilot != null)
                        {
                            // ✅ Assign numeric Drawn ID as string (e.g., "1", "2", ...)
                            pilot.Drawn = drawIndex.ToString();
                            result.Add(pilot);
                            drawIndex++;
                        }
                    }
                }
            }

            return result;
        }

        public static void UpdateFlyingOrderSheet(List<Pilots> pilots, ExcelWorksheet shtFlyingOrder, ExcelWorksheet shtPilots)
        {
            for (int i = 0; i < pilots.Count; i++)
            {
                int row = i + 3;
                var pilot = pilots[i];

                // Update the flying order sheet
                UpdateSheet(row, pilot, i + 1, shtFlyingOrder);

                // 🔍 Find the original row in the Pilots sheet using Name and Team
                for (int r = 3; shtPilots.Cells[r, Plts.Name].Value != null; r++)
                {
                    string name = shtPilots.Cells[r, Plts.Name].Value?.ToString()?.Trim() ?? "";
                    string team = shtPilots.Cells[r, Plts.Team].Value?.ToString()?.Trim() ?? "";

                    if (name == pilot.Name?.Trim() && team == pilot.Team?.Trim())
                    {
                        // ✅ Write the Drawn ID back into the original Pilot row
                        shtPilots.Cells[r, Plts.PilotID].Value = pilot.Drawn;
                        break;
                    }
                }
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


        public static void UpdateIndividualStandings(
    List<Pilots> pilots,
    ExcelWorksheet shtIndStand,
    ExcelWorksheet shtIndividualRaw,
    bool cat1)
        {
            if (shtIndStand == null || shtIndividualRaw == null) return;

            const int StartRow = 3;

            for (int i = 0; i < pilots.Count; i++)
            {
                var pilot = pilots[i];
                string pilotIdValue = cat1 ? (i + 1).ToString() : pilot.Drawn ?? (i + 1).ToString();

                // -- Update IndividualStanding --
                shtIndStand.Cells[i + StartRow, 1].Value = i + 1; // Rank
                shtIndStand.Cells[i + StartRow, IS.PilotID].Value = pilotIdValue;
                shtIndStand.Cells[i + StartRow, IS.Name].Value = pilot.Name;
                shtIndStand.Cells[i + StartRow, IS.Team].Value = pilot.Team;
                shtIndStand.Cells[i + StartRow, ISFormat.Nation].Value = pilot.Nation;
                shtIndStand.Cells[i + StartRow, ISFormat.Gender].Value = pilot.Gender;
                shtIndStand.Cells[i + StartRow, ISFormat.Junior].Value = pilot.Junior;
                shtIndStand.Cells[i + StartRow, ISFormat.Master].Value = pilot.Master;

                // -- Update IndividualRaw --
                shtIndividualRaw.Cells[i + StartRow, 1].Value = i + 1; // Rank (can be copied from IndStand if needed)
                shtIndividualRaw.Cells[i + StartRow, IS.PilotID].Value = pilotIdValue;
                shtIndividualRaw.Cells[i + StartRow, IS.Name].Value = pilot.Name;
                shtIndividualRaw.Cells[i + StartRow, IS.Team].Value = pilot.Team;
                shtIndividualRaw.Cells[i + StartRow, ISFormat.Nation].Value = pilot.Nation;
                shtIndividualRaw.Cells[i + StartRow, ISFormat.Gender].Value = pilot.Gender;
                shtIndividualRaw.Cells[i + StartRow, ISFormat.Junior].Value = pilot.Junior;
                shtIndividualRaw.Cells[i + StartRow, ISFormat.Master].Value = pilot.Master;
            }
        }


        public static void UpdateSheet(int row, Pilots pilot, int index, ExcelWorksheet shtFlyingOrder)
        {
            if (shtFlyingOrder == null) return; // Ensure the sheet is not null

            // Update the cells in the sheet for the given row
            shtFlyingOrder.Cells[row, FO.PilotID].Value = pilot.Drawn ?? index.ToString(); // Pilot ID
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
                    shtFStanding.Cells[row, FS.PilotID].Value = pilots[i].Drawn ?? (i + 1).ToString(); // Index as Pilot ID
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
                shtJStanding.Cells[row, JS.PilotID].Value = pilot.Drawn ?? (pilots.IndexOf(pilot) + 1).ToString(); // Index as Pilot ID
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
                shtMStanding.Cells[row, MS.PilotID].Value = pilot.Drawn ?? (pilots.IndexOf(pilot) + 1).ToString(); // Index as Pilot ID
                shtMStanding.Cells[row, MS.Name].Value = pilot.Name;
                shtMStanding.Cells[row, MS.Team].Value = pilot.Team;
                row++;
            }
        }
    }
}
