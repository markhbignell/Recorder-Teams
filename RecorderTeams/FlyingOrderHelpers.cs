using OfficeOpenXml;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RecorderTeams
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
                    Number = sheet.Cells[r, Plts.PilotID].GetValue<int>(),
                    Name = sheet.Cells[r, Plts.Name].GetValue<string>(),
                    Team = sheet.Cells[r, Plts.Team].GetValue<string>(),
                    Nation = sheet.Cells[r, Plts.Nation].GetValue<string>(),
                    TeamPos = sheet.Cells[r, Plts.TPos].GetValue<int>(),
                    Gender = sheet.Cells[r, Plts.Gender].GetValue<string>(),
                    Junior = sheet.Cells[r, Plts.Junior].GetValue<string>(),
                    Master = sheet.Cells[r, Plts.Master].GetValue<string>(),
                    WprsRank = sheet.Cells[r, Plts.WrpsRank].GetValue<int>()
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
        public static List<Pilots> GenerateFlyingOrderByWprs(List<Pilots> pilots)
        {
            var orderedPilots = pilots
                .OrderByDescending(p => p.WprsRank)
                .ThenBy(p => p.Name)
                .ToList();

            int drawIndex = 1;

            foreach (var pilot in orderedPilots)
            {
                pilot.Drawn = drawIndex.ToString();
                drawIndex++;
            }

            return orderedPilots;
        }


        /*   public static List<Pilots> GenerateFlyingOrderByCountry(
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
                               p.Team == country.Name && // ✅ correct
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
           }*/

        public static List<Pilots> GenerateFlyingOrderByCountry(
    List<Country> countries,
    List<Pilots> pilots,
    int maxTeamSize)
        {
            var result = new List<Pilots>();
            var orderedCountries = countries.OrderBy(c => c.Draw).ToList();
            int drawIndex = 1;

            // Phase 1: regular team members (1..maxTeamSize)
            for (int pos = 1; pos <= maxTeamSize; pos++)
            {
                foreach (var country in orderedCountries)
                {
                    var pilot = pilots.FirstOrDefault(p =>
                        string.Equals(p.Team?.Trim(), country.Name?.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        p.TeamPos == pos);

                    if (pilot != null)
                    {
                        pilot.Drawn = drawIndex.ToString();
                        result.Add(pilot);
                        drawIndex++;
                    }
                }
            }

            // Phase 2: individuals / extra pilots (maxTeamSize + 1 and above)
            int maxPilotPos = pilots.Count > 0 ? pilots.Max(p => p.TeamPos) : maxTeamSize;

            for (int pos = maxTeamSize + 1; pos <= maxPilotPos; pos++)
            {
                foreach (var country in orderedCountries)
                {
                    var pilot = pilots.FirstOrDefault(p =>
                        string.Equals(p.Team?.Trim(), country.Name?.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        p.TeamPos == pos);

                    if (pilot != null)
                    {
                        pilot.Drawn = drawIndex.ToString();
                        result.Add(pilot);
                        drawIndex++;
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

                // ✅ Update the flying order sheet
                UpdateSheet(row, pilot, shtFlyingOrder);

                // 🔍 Find the matching pilot in the Pilots sheet (by Name and Team)
                for (int r = 3; shtPilots.Cells[r, Plts.Name].Value != null; r++)
                {
                    string name = shtPilots.Cells[r, Plts.Name].Value?.ToString()?.Trim() ?? "";
                    string team = shtPilots.Cells[r, Plts.Team].Value?.ToString()?.Trim() ?? "";

                    if (name == pilot.Name?.Trim() && team == pilot.Team?.Trim())
                    {
                        var cell = shtPilots.Cells[r, Plts.PilotID];

                        if (int.TryParse(pilot.Drawn, out int pilotId))
                        {
                            cell.Style.Numberformat.Format = "0";  // ✅ force numeric format
                            cell.Value = pilotId;                  // ✅ write as integer
                        }
                        else
                        {
                            cell.Value = pilot.Drawn;              // fallback if not numeric
                        }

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

            int row = 3;
            int rank = 1;

            foreach (var country in countries)
            {
                string name = country.Name?.Trim() ?? "";

                if (!string.IsNullOrWhiteSpace(name) &&
                    !name.StartsWith("Indiv", StringComparison.OrdinalIgnoreCase))
                {
                    sht.Cells[row, TS.Rank].Value = rank++;
                    sht.Cells[row, TS.Team].Value = name;
                    row++; // only increment row if we write a value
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
                int row = i + StartRow;

                // -- Update IndividualStanding --
                shtIndStand.Cells[row, IS.Rank].Value = i + 1;

                var idCell1 = shtIndStand.Cells[row, IS.PilotID];
                if (int.TryParse(pilotIdValue, out int idVal1))
                {
                    idCell1.Style.Numberformat.Format = "0"; // numeric format
                    idCell1.Value = idVal1;
                }
                else
                {
                    idCell1.Value = pilotIdValue;
                }

                shtIndStand.Cells[row, IS.Name].Value = pilot.Name;
                shtIndStand.Cells[row, IS.Team].Value = pilot.Team;
                shtIndStand.Cells[row, ISFormat.Nation].Value = pilot.Nation;
                shtIndStand.Cells[row, ISFormat.Gender].Value = pilot.Gender;
                shtIndStand.Cells[row, ISFormat.Junior].Value = pilot.Junior;
                shtIndStand.Cells[row, ISFormat.Master].Value = pilot.Master;

                // -- Update IndividualRaw --
                shtIndividualRaw.Cells[row, IS.Rank].Value = i + 1;

                var idCell2 = shtIndividualRaw.Cells[row, IS.PilotID];
                if (int.TryParse(pilotIdValue, out int idVal2))
                {
                    idCell2.Style.Numberformat.Format = "0"; // numeric format
                    idCell2.Value = idVal2;
                }
                else
                {
                    idCell2.Value = pilotIdValue;
                }

                shtIndividualRaw.Cells[row, IS.Name].Value = pilot.Name;
                shtIndividualRaw.Cells[row, IS.Team].Value = pilot.Team;
                shtIndividualRaw.Cells[row, ISFormat.Nation].Value = pilot.Nation;
                shtIndividualRaw.Cells[row, ISFormat.Gender].Value = pilot.Gender;
                shtIndividualRaw.Cells[row, ISFormat.Junior].Value = pilot.Junior;
                shtIndividualRaw.Cells[row, ISFormat.Master].Value = pilot.Master;
            }
        }



        public static void UpdateSheet(int row, Pilots pilot, ExcelWorksheet shtFlyingOrder)
        {
            if (shtFlyingOrder == null) return;

            // ✅ Format and write Pilot ID as number
            var idCell = shtFlyingOrder.Cells[row, FO.PilotID];
            if (int.TryParse(pilot.Drawn, out int pilotId))
            {
                idCell.Style.Numberformat.Format = "0"; // force numeric display
                idCell.Value = pilotId;
            }
            else
            {
                idCell.Value = pilot.Drawn;
            }

            // Write other pilot details
            shtFlyingOrder.Cells[row, FO.Name].Value = pilot.Name;
            shtFlyingOrder.Cells[row, FO.Team].Value = pilot.Team;
            shtFlyingOrder.Cells[row, FO.Nation].Value = pilot.Nation;
            shtFlyingOrder.Cells[row, FO.Position].Value = pilot.TeamPos;
            shtFlyingOrder.Cells[row, FO.Gender].Value = pilot.Gender;
            shtFlyingOrder.Cells[row, FO.Junior].Value = pilot.Junior;
            shtFlyingOrder.Cells[row, FO.Master].Value = pilot.Master;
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

            int row = 3;
            for (int i = 0; i < pilots.Count; i++)
            {
                if (pilots[i].Gender == gender)
                {
                    shtFStanding.Cells[row, FS.Rank].Value = row - 2;

                    var idCell = shtFStanding.Cells[row, FS.PilotID];
                    if (int.TryParse(pilots[i].Drawn, out int pilotId))
                    {
                        idCell.Style.Numberformat.Format = "0";
                        idCell.Value = pilotId;
                    }
                    else
                    {
                        idCell.Value = pilots[i].Drawn;
                    }

                    shtFStanding.Cells[row, FS.Name].Value = pilots[i].Name;
                    shtFStanding.Cells[row, FS.Team].Value = pilots[i].Team;
                    row++;
                }
            }
        }

        public static void UpdateJuniorStanding(List<Pilots> pilots, ExcelWorksheet shtJStanding)
        {
            if (shtJStanding == null) return;

            int row = 3;
            foreach (var pilot in pilots.Where(p => p.Junior == "Y"))
            {
                shtJStanding.Cells[row, JS.Rank].Value = row - 2;

                var idCell = shtJStanding.Cells[row, JS.PilotID];
                if (int.TryParse(pilot.Drawn, out int pilotId))
                {
                    idCell.Style.Numberformat.Format = "0";
                    idCell.Value = pilotId;
                }
                else
                {
                    idCell.Value = pilot.Drawn;
                }

                shtJStanding.Cells[row, JS.Name].Value = pilot.Name;
                shtJStanding.Cells[row, JS.Team].Value = pilot.Team;
                row++;
            }
        }

        public static void UpdateMasterStanding(List<Pilots> pilots, ExcelWorksheet shtMStanding)
        {
            if (shtMStanding == null) return;

            int row = 3;
            foreach (var pilot in pilots.Where(p => p.Master == "Y"))
            {
                shtMStanding.Cells[row, MS.Rank].Value = row - 2;

                var idCell = shtMStanding.Cells[row, MS.PilotID];
                if (int.TryParse(pilot.Drawn, out int pilotId))
                {
                    idCell.Style.Numberformat.Format = "0";
                    idCell.Value = pilotId;
                }
                else
                {
                    idCell.Value = pilot.Drawn;
                }

                shtMStanding.Cells[row, MS.Name].Value = pilot.Name;
                shtMStanding.Cells[row, MS.Team].Value = pilot.Team;
                row++;
            }
        }

    }
}
