using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace myFirst
{
    public static class WorksheetBuilder
    {
        private static readonly TFormat Teams = new();
        private static readonly PFormat Plts = new();
        private static readonly JFormat Jdgs = new();
        private static readonly ISFormat IS = new();
        private static readonly FSFormat FS = new();
        private static readonly JSFormat JS = new();
        private static readonly MSFormat MS = new();
        private static readonly TSFormat TS = new();
        private static readonly FOFormat FO = new();
        private static readonly COFormat CO = new();
        private static readonly RptIFormat RI = new();
        private static readonly Participants Pa = new();
        public static void CreateTeamsSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Teams");

            sheet.Cells["A2"].Value = "Name";
            sheet.Cells["B2"].Value = "Team";
            sheet.Cells["C2"].Value = "Team Size";
            sheet.Cells["D2"].Value = "Draw";
            sheet.Cells["B1"].Formula = "countA(A3:A1000)";

            sheet.Column(2).Width = 24;

            using var range = sheet.Cells["A2:E2"];
            range.Style.WrapText = true;
        }

        // Add methods like this for other sheets:
        public static void CreatePilotsSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Pilots");
            sheet.Column(Plts.PilotID).Width = 5;
            sheet.Column(Plts.FName).Width = 10;
            sheet.Column(Plts.LName).Width = 18;
            sheet.Column(Plts.Name).Width = 18;
            sheet.Column(Plts.Team).Width = 9;
            sheet.Column(Plts.TPos).Width = 9;
            sheet.Column(Plts.Gender).Width = 7;
            sheet.Column(Plts.Junior).Width = 7;
            sheet.Column(Plts.Master).Width = 7;
            sheet.Column(Plts.DOB).Width = 11;
            sheet.Column(Plts.FAIId).Width = 7;
            sheet.Column(Plts.CIVLId).Width = 7;
            sheet.Column(Plts.WrpsRank).Width = 7;
            sheet.Column(Plts.NatId).Width = 7;
            sheet.Column(Plts.ParaManufact).Width = 15;
            sheet.Column(Plts.ParaModel).Width = 15;
            sheet.Column(Plts.ParaCert).Width = 10;
            sheet.Column(Plts.ParaSize).Width = 7;
            sheet.Column(Plts.Sponsor).Width = 30;
            sheet.Column(Plts.DrawNo).Width = 7;
            sheet.Column(Plts.Nation).Width = 7;
            sheet.Cells[2, Plts.PilotID].Value = "Pilot #";
            sheet.Cells[2, Plts.FName].Value = "First Name";
            sheet.Cells[2, Plts.LName].Value = "Last Name";
            sheet.Cells[2, Plts.Name].Value = "Scoreboard Name";
            sheet.Cells[2, Plts.Team].Value = "Team";
            sheet.Cells[2, Plts.TPos].Value = "Team Position";
            sheet.Cells[2, Plts.Gender].Value = "Gender";
            sheet.Cells[2, Plts.Junior].Value = "Junior";
            sheet.Cells[2, Plts.Master].Value = "Master";
            sheet.Cells[2, Plts.DOB].Value = "DOB";
            sheet.Cells[2, Plts.FAIId].Value = "FAI ID";
            sheet.Cells[2, Plts.CIVLId].Value = "CIVL ID";
            sheet.Cells[2, Plts.WrpsRank].Value = "WRPS Rank";
            sheet.Cells[2, Plts.NatId].Value = "National ID";
            sheet.Cells[2, Plts.ParaManufact].Value = "Glider Manufacturer";
            sheet.Cells[2, Plts.ParaModel].Value = "Glider Model";
            sheet.Cells[2, Plts.ParaCert].Value = "Glider Cert.";
            sheet.Cells[2, Plts.ParaSize].Value = "Glider Size";
            sheet.Cells[2, Plts.Sponsor].Value = "Sponsor";
            sheet.Cells[2, Plts.DrawNo].Value = "Flying Order";
            sheet.Cells[2, Plts.Nation].Value = "Nation";
            sheet.Cells[1, Plts.PilotID].Formula = "MAX(A3:A200)";
            sheet.Cells[1, Plts.FName].Formula = "count(A3:A200)";
            sheet.Cells[1, Plts.Name].Formula = "counta(A3:A200)";
            sheet.Cells[1, Plts.Gender].Formula = "COUNTIF(G3: G200, \"F\")";
            sheet.Cells[1, Plts.Junior].Formula = "COUNTIF(H3: H200, \"Y\")";
            sheet.Cells[1, Plts.Master].Formula = "COUNTIF(I3: I200, \"Y\")";
            sheet.Cells["J3:J200"].Style.Numberformat.Format = @"dd/mm/yyyy";
            using var range = sheet.Cells["A2:U2"];
            range.Style.WrapText = true;
        }

        public static void CreateJudgesSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Judges");
            sheet.Cells["A2"].Value = "Name";
            sheet.Cells["B2"].Value = "Role";
            sheet.Cells["C2"].Value = "CIVL ID";
            sheet.Cells["B1"].Formula = "count(A3:A1000)";
            sheet.Cells["J2"].Value = "Roles";
            sheet.Cells["J3"].Value = "Chief Judge";
            sheet.Cells["J4"].Value = "Event Judge";
            sheet.Cells["J5"].Value = "Target Judge";
            sheet.Cells["J6"].Value = "Recorder";
            sheet.Cells["J7"].Value = "Launch Marshall";
            sheet.Column(1).Width = 10;
            sheet.Column(2).Width = 10;
            sheet.Column(3).Width = 7;
            using var range = sheet.Cells["A2:C2"];
            range.Style.WrapText = true;
        }


        // CreateFlyingOrderSheet
        public static void CreateFlyingOrderSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Order");
            sheet.Cells[2, FO.PilotID].Value = "Pilot #";
            sheet.Cells[2, FO.Name].Value = "Name";
            sheet.Cells[2, FO.Team].Value = "Team";
            sheet.Cells[2, FO.Position].Value = "Team Pos";
            sheet.Cells[2, FO.Gender].Value = "Gender";
            sheet.Cells[2, FO.Junior].Value = "Junior";
            sheet.Cells[2, FO.Master].Value = "Master";
            sheet.Column(FO.PilotID).Width = 5;
            sheet.Column(FO.Name).Width = 18;
            sheet.Column(FO.Team).Width = 10;
            sheet.Column(FO.Position).Width = 7;
            sheet.Column(FO.Gender).Width = 7;
            sheet.Column(FO.Junior).Width = 7;
            sheet.Column(FO.Master).Width = 7;

            using (var range = sheet.Cells["A:A"])
            {
                range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            }
            using (var range = sheet.Cells["C:G"])
            {
                range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            }
            using (var range = sheet.Cells["A2:G2"])
            {
                range.Style.WrapText = true;
            }

        }
        // CreateScoresSheet
        public static void CreateScoresSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("Scores");
            sheet.Cells["A2"].Value = "Date";
            sheet.Cells["B2"].Value = "Time";
            sheet.Cells["C2"].Value = "Pilot #";
            sheet.Column(3).Width = 5;
            sheet.Cells["D2"].Value = "Name";
            sheet.Cells["E2"].Value = "Team";
            sheet.Cells["F2"].Value = "Round";
            sheet.Cells["G2"].Value = "Score";
            sheet.Cells["H2"].Value = "Wind Speed";
            sheet.Cells["I2"].Value = "Wind Dir.";
            sheet.Cells["J2"].Value = "Re - Flight";
            sheet.Cells["K2"].Value = "Flight Status";
            sheet.Cells["L2"].Value = "Note";
            sheet.Cells["B1"].Formula = "count(C:C)";
            sheet.Column(1).Width = 10;
            sheet.Column(2).Width = 10;
            sheet.Column(3).Width = 7;
            sheet.Column(4).Width = 18;
            sheet.Column(5).Width = 10;
            sheet.Column(6).Width = 7;
            sheet.Column(7).Width = 7;
            sheet.Column(8).Width = 7;
            sheet.Column(9).Width = 7;
            sheet.Column(10).Width = 7;
            sheet.Column(11).Width = 7;
            sheet.Column(12).Width = 40;
            using var range = sheet.Cells["A2:L2"];
            range.Style.WrapText = true;

        }
        // CreateIndividualStandingSheet
        public static void CreateIndividualStandingSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("IndividualStanding");
            sheet.Cells[2, IS.Rank].Value = "Rank";
            sheet.Column(1).Width = 5;
            sheet.Cells[2, IS.PilotID].Value = "Pilot #";
            sheet.Cells[2, IS.Name].Value = "Name";
            sheet.Cells[2, IS.Nation].Value = "Team";
            sheet.Cells[2, IS.Gender].Value = "Gender";
            sheet.Cells[2, IS.Junior].Value = "Junior";
            sheet.Cells[2, IS.Master].Value = "Master";
            sheet.Cells[2, IS.Score].Value = "Score";
            sheet.Cells[2, IS.R1].Value = "R1";
            sheet.Cells[2, IS.R2].Value = "R2";
            sheet.Cells[2, IS.R3].Value = "R3";
            sheet.Cells[2, IS.R4].Value = "R4";
            sheet.Cells[2, IS.R5].Value = "R5";
            sheet.Cells[2, IS.R6].Value = "R6";
            sheet.Cells[2, IS.R7].Value = "R7";
            sheet.Cells[2, IS.R8].Value = "R8";
            sheet.Cells[2, IS.R9].Value = "R9";
            sheet.Cells[2, IS.R10].Value = "R10";
            sheet.Cells[2, IS.R11].Value = "R11";
            sheet.Cells[2, IS.R12].Value = "R12";
            sheet.Cells["B2:T2"].AutoFilter = true;
            sheet.Column(IS.Rank).Width = 7;
            sheet.Column(IS.Name).Width = 7;
            sheet.Column(IS.Name).Width = 18;
            sheet.Column(IS.Nation).Width = 10;
            sheet.Column(IS.Gender).Width = 7;
            sheet.Column(IS.Junior).Width = 7;
            sheet.Column(IS.Master).Width = 7;
            sheet.Column(IS.Score).Width = 8;
            sheet.Column(IS.R1).Width = 5;
            sheet.Column(IS.R2).Width = 5;
            sheet.Column(IS.R3).Width = 5;
            sheet.Column(IS.R4).Width = 5;
            sheet.Column(IS.R5).Width = 5;
            sheet.Column(IS.R6).Width = 5;
            sheet.Column(IS.R7).Width = 5;
            sheet.Column(IS.R8).Width = 5;
            sheet.Column(IS.R9).Width = 5;
            sheet.Column(IS.R10).Width = 5;
            sheet.Column(IS.R11).Width = 5;
            sheet.Column(IS.R12).Width = 5;
        }
        // CreateTeamStandingSheet
        public static void CreateTeamStandingSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("TeamStanding");
            sheet.Cells[2, TS.Rank].Value = "Rank";
            sheet.Cells[2, TS.Team].Value = "Team";
            sheet.Cells[2, TS.Score].Value = "Score";
            sheet.Cells[2, TS.R1].Value = "R1";
            sheet.Cells[2, TS.R2].Value = "R2";
            sheet.Cells[2, TS.R3].Value = "R3";
            sheet.Cells[2, TS.R4].Value = "R4";
            sheet.Cells[2, TS.R5].Value = "R5";
            sheet.Cells[2, TS.R6].Value = "R6";
            sheet.Cells[2, TS.R7].Value = "R7";
            sheet.Cells[2, TS.R8].Value = "R8";
            sheet.Cells[2, TS.R9].Value = "R9";
            sheet.Cells[2, TS.R10].Value = "R10";
            sheet.Cells[2, TS.R11].Value = "R11";
            sheet.Cells[2, TS.R12].Value = "R12";
            sheet.Cells["B2:O2"].AutoFilter = true;
            sheet.Column(TS.Rank).Width = 7;
            sheet.Column(TS.Team).Width = 10;
            sheet.Column(TS.Score).Width = 10;
            sheet.Column(TS.R1).Width = 5;
            sheet.Column(TS.R2).Width = 5;
            sheet.Column(TS.R3).Width = 5;
            sheet.Column(TS.R4).Width = 5;
            sheet.Column(TS.R5).Width = 5;
            sheet.Column(TS.R6).Width = 5;
            sheet.Column(TS.R7).Width = 5;
            sheet.Column(TS.R8).Width = 5;
            sheet.Column(TS.R9).Width = 5;
            sheet.Column(TS.R10).Width = 5;
            sheet.Column(TS.R11).Width = 5;
            sheet.Column(TS.R12).Width = 5;
        }
        // CreateFemaleStandingSheet
        public static void CreateFemaleStandingSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("FemaleStanding");
            sheet.Cells[2, FS.Rank].Value = "Rank";
            sheet.Cells[2, FS.PilotID].Value = "Pilot #";
            sheet.Cells[2, FS.Name].Value = "Name";
            sheet.Cells[2, FS.Team].Value = "Team";
            sheet.Cells[2, FS.Score].Value = "Score";
            sheet.Cells[2, FS.R1].Value = "R1";
            sheet.Cells[2, FS.R2].Value = "R2";
            sheet.Cells[2, FS.R3].Value = "R3";
            sheet.Cells[2, FS.R4].Value = "R4";
            sheet.Cells[2, FS.R5].Value = "R5";
            sheet.Cells[2, FS.R6].Value = "R6";
            sheet.Cells[2, FS.R7].Value = "R7";
            sheet.Cells[2, FS.R8].Value = "R8";
            sheet.Cells[2, FS.R9].Value = "R9";
            sheet.Cells[2, FS.R10].Value = "R10";
            sheet.Cells[2, FS.R11].Value = "R11";
            sheet.Cells[2, FS.R12].Value = "R12";
            sheet.Cells["B2:Q2"].AutoFilter = true;
            sheet.Column(FS.Rank).Width = 7;
            sheet.Column(FS.PilotID).Width = 7;
            sheet.Column(FS.Name).Width = 18;
            sheet.Column(FS.Team).Width = 10;
            sheet.Column(FS.Score).Width = 8;
            sheet.Column(FS.R1).Width = 5;
            sheet.Column(FS.R2).Width = 5;
            sheet.Column(FS.R3).Width = 5;
            sheet.Column(FS.R4).Width = 5;
            sheet.Column(FS.R5).Width = 5;
            sheet.Column(FS.R6).Width = 5;
            sheet.Column(FS.R7).Width = 5;
            sheet.Column(FS.R8).Width = 5;
            sheet.Column(FS.R9).Width = 5;
            sheet.Column(FS.R10).Width = 5;
            sheet.Column(FS.R11).Width = 5;
            sheet.Column(FS.R12).Width = 5;
        }
        // CreateJuniorStandingSheet
        public static void CreateJuniorStandingSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("JuniorStanding");
            sheet.Cells[2, JS.Rank].Value = "Rank";
            sheet.Cells[2, JS.PilotID].Value = "Pilot #";
            sheet.Cells[2, JS.Name].Value = "Name";
            sheet.Cells[2, JS.Team].Value = "Team";
            sheet.Cells[2, JS.Score].Value = "Score";
            sheet.Cells[2, JS.R1].Value = "R1";
            sheet.Cells[2, JS.R2].Value = "R2";
            sheet.Cells[2, JS.R3].Value = "R3";
            sheet.Cells[2, JS.R4].Value = "R4";
            sheet.Cells[2, JS.R5].Value = "R5";
            sheet.Cells[2, JS.R6].Value = "R6";
            sheet.Cells[2, JS.R7].Value = "R7";
            sheet.Cells[2, JS.R8].Value = "R8";
            sheet.Cells[2, JS.R9].Value = "R9";
            sheet.Cells[2, JS.R10].Value = "R10";
            sheet.Cells[2, JS.R11].Value = "R11";
            sheet.Cells[2, JS.R12].Value = "R12";
            sheet.Cells["B2:Q2"].AutoFilter = true;
            sheet.Column(JS.Rank).Width = 7;
            sheet.Column(JS.PilotID).Width = 7;
            sheet.Column(JS.Name).Width = 18;
            sheet.Column(JS.Team).Width = 10;
            sheet.Column(JS.Score).Width = 8;
            sheet.Column(JS.R1).Width = 5;
            sheet.Column(JS.R2).Width = 5;
            sheet.Column(JS.R3).Width = 5;
            sheet.Column(JS.R4).Width = 5;
            sheet.Column(JS.R5).Width = 5;
            sheet.Column(JS.R6).Width = 5;
            sheet.Column(JS.R7).Width = 5;
            sheet.Column(JS.R8).Width = 5;
            sheet.Column(JS.R9).Width = 5;
            sheet.Column(JS.R10).Width = 5;
            sheet.Column(JS.R11).Width = 5;
            sheet.Column(JS.R12).Width = 5;
        }
        // CreateMasterStandingSheet
        public static void CreateMasterStandingSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("MasterStanding");
            sheet.Cells[2, MS.Rank].Value = "Rank";
            sheet.Cells[2, MS.PilotID].Value = "Pilot #";
            sheet.Cells[2, MS.Name].Value = "Name";
            sheet.Cells[2, MS.Team].Value = "Team";
            sheet.Cells[2, MS.Score].Value = "Score";
            sheet.Cells[2, MS.R1].Value = "R1";
            sheet.Cells[2, MS.R2].Value = "R2";
            sheet.Cells[2, MS.R3].Value = "R3";
            sheet.Cells[2, MS.R4].Value = "R4";
            sheet.Cells[2, MS.R5].Value = "R5";
            sheet.Cells[2, MS.R6].Value = "R6";
            sheet.Cells[2, MS.R7].Value = "R7";
            sheet.Cells[2, MS.R8].Value = "R8";
            sheet.Cells[2, MS.R9].Value = "R9";
            sheet.Cells[2, MS.R10].Value = "R10";
            sheet.Cells[2, MS.R11].Value = "R11";
            sheet.Cells[2, MS.R12].Value = "R12";
            sheet.Cells["B2:Q2"].AutoFilter = true;
            sheet.Column(MS.Rank).Width = 7;
            sheet.Column(MS.PilotID).Width = 7;
            sheet.Column(MS.Name).Width = 18;
            sheet.Column(MS.Team).Width = 10;
            sheet.Column(MS.Score).Width = 8;
            sheet.Column(MS.R1).Width = 5;
            sheet.Column(MS.R2).Width = 5;
            sheet.Column(MS.R3).Width = 5;
            sheet.Column(MS.R4).Width = 5;
            sheet.Column(MS.R5).Width = 5;
            sheet.Column(MS.R6).Width = 5;
            sheet.Column(MS.R7).Width = 5;
            sheet.Column(MS.R8).Width = 5;
            sheet.Column(MS.R9).Width = 5;
            sheet.Column(MS.R10).Width = 5;
            sheet.Column(MS.R11).Width = 5;
            sheet.Column(MS.R12).Width = 5;
        }
        // CreateIndividualReportSheet
        public static void CreateIndividualReportSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("RptI");
            sheet.Cells[2, RI.Rank].Value = "Rank";
            sheet.Cells[2, RI.PilotID].Value = "Pilot #";
            sheet.Cells[2, RI.Name].Value = "Name";
            sheet.Cells[2, RI.Nation].Value = "Team";
            sheet.Cells[2, RI.Score].Value = "Score";
            sheet.Cells[2, RI.R1].Value = "R1";
            sheet.Cells[2, RI.R2].Value = "R2";
            sheet.Cells[2, RI.R3].Value = "R3";
            sheet.Cells[2, RI.R4].Value = "R4";
            sheet.Cells[2, RI.R5].Value = "R5";
            sheet.Cells[2, RI.R6].Value = "R6";
            sheet.Cells[2, RI.R7].Value = "R7";
            sheet.Cells[2, RI.R8].Value = "R8";
            sheet.Cells[2, RI.R9].Value = "R9";
            sheet.Cells[2, RI.R10].Value = "R10";
            sheet.Cells[2, RI.R11].Value = "R11";
            sheet.Cells[2, RI.R12].Value = "R12";
            sheet.Cells["B2:R2"].AutoFilter = true;
            sheet.Column(RI.Rank).Width = 6;
            sheet.Column(RI.PilotID).Width = 6;
            sheet.Column(RI.Name).Width = 18;
            sheet.Column(RI.Team).Width = 18;
            sheet.Column(RI.Nation).Width = 9;
            sheet.Column(RI.Score).Width = 8;
            sheet.Column(RI.R1).Width = 5;
            sheet.Column(RI.R2).Width = 5;
            sheet.Column(RI.R3).Width = 5;
            sheet.Column(RI.R4).Width = 5;
            sheet.Column(RI.R5).Width = 5;
            sheet.Column(RI.R6).Width = 5;
            sheet.Column(RI.R7).Width = 5;
            sheet.Column(RI.R8).Width = 5;
            sheet.Column(RI.R9).Width = 5;
            sheet.Column(RI.R10).Width = 5;
            sheet.Column(RI.R11).Width = 5;
            sheet.Column(RI.R12).Width = 5;
            using (var range = sheet.Cells["E:R"])
            {
                range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            }
            using (var range = sheet.Cells["A:B"])
            {
                range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            }
            using (var range = sheet.Cells["A2:R2"])
            {
                range.Style.WrapText = true;
            }
            sheet.Cells[3, RI.PilotID].Formula = @"IF(LEN(IndividualStanding!B3) > 0, IndividualStanding!B3, """")";
            sheet.Cells[3, RI.Name].Formula = @"IF(LEN(IndividualStanding!C3) > 0, IndividualStanding!C3, """")";
            sheet.Cells[3, RI.Team].Formula = @"IF(LEN(IndividualStanding!D3) > 0, IndividualStanding!D3, """")";
            sheet.Cells[3, RI.Nation].Formula = @"IF(LEN(IndividualStanding!E3) > 0, IndividualStanding!E3, """")";
            sheet.Cells[3, RI.Score].Formula = @"IF(LEN(IndividualStanding!I3) > 0, IndividualStanding!I3, """")";
            sheet.Cells[3, RI.R1].Formula = @"IF(LEN(IndividualStanding!J3) > 0, IndividualStanding!J3, """")";
            sheet.Cells[3, RI.R2].Formula = @"IF(LEN(IndividualStanding!K3) > 0, IndividualStanding!K3, """")";
            sheet.Cells[3, RI.R3].Formula = @"IF(LEN(IndividualStanding!L3) > 0, IndividualStanding!L3, """")";
            sheet.Cells[3, RI.R4].Formula = @"IF(LEN(IndividualStanding!M3) > 0, IndividualStanding!M3, """")";
            sheet.Cells[3, RI.R5].Formula = @"IF(LEN(IndividualStanding!N3) > 0, IndividualStanding!N3, """")";
            sheet.Cells[3, RI.R6].Formula = @"IF(LEN(IndividualStanding!O3) > 0, IndividualStanding!O3, """")";
            sheet.Cells[3, RI.R7].Formula = @"IF(LEN(IndividualStanding!P3) > 0, IndividualStanding!P3, """")";
            sheet.Cells[3, RI.R8].Formula = @"IF(LEN(IndividualStanding!Q3) > 0, IndividualStanding!Q3, """")";
            sheet.Cells[3, RI.R9].Formula = @"IF(LEN(IndividualStanding!R3) > 0, IndividualStanding!R3, """")";
            sheet.Cells[3, RI.R10].Formula = @"IF(LEN(IndividualStanding!S3) > 0, IndividualStanding!S3, """")";
            sheet.Cells[3, RI.R11].Formula = @"IF(LEN(IndividualStanding!T3) > 0, IndividualStanding!T3, """")";
            sheet.Cells[3, RI.R12].Formula = @"IF(LEN(IndividualStanding!U3) > 0, IndividualStanding!U3, """")";
        }
        // CreateCIVLOverallReportSheet
        public static void CreateCIVLOverallReportSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("RptOCIVL");
            sheet.Cells[2, CO.Rank].Value = "Rank";
            sheet.Cells[2, CO.PilotID].Value = "Pilot #";
            sheet.Cells[2, CO.FName].Value = "First Name";
            sheet.Cells[2, CO.LName].Value = "Last Name";
            sheet.Cells[2, CO.Nation].Value = "Nation";
            sheet.Cells[2, CO.Gender].Value = "Gender";
            sheet.Cells[2, CO.Glider].Value = "Glider";
            sheet.Cells[2, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[2, CO.Score].Value = "Score";
            sheet.Cells[2, CO.R1].Value = "R1";
            sheet.Cells[2, CO.R2].Value = "R2";
            sheet.Cells[2, CO.R3].Value = "R3";
            sheet.Cells[2, CO.R4].Value = "R4";
            sheet.Cells[2, CO.R5].Value = "R5";
            sheet.Cells[2, CO.R6].Value = "R6";
            sheet.Cells[2, CO.R7].Value = "R7";
            sheet.Cells[2, CO.R8].Value = "R8";
            sheet.Cells[2, CO.R9].Value = "R9";
            sheet.Cells[2, CO.R10].Value = "R10";
            sheet.Cells[2, CO.R11].Value = "R11";
            sheet.Cells[2, CO.R12].Value = "R12";
            sheet.Column(CO.Rank).Width = 5;
            sheet.Column(CO.PilotID).Width = 7;
            sheet.Column(CO.FName).Width = 18;
            sheet.Column(CO.LName).Width = 18;
            sheet.Column(CO.Nation).Width = 7;
            sheet.Column(CO.Gender).Width = 7;
            sheet.Column(CO.Glider).Width = 12;
            sheet.Column(CO.Sponsor).Width = 18;
            sheet.Column(CO.Score).Width = 8;
            sheet.Column(CO.R1).Width = 5;
            sheet.Column(CO.R2).Width = 5;
            sheet.Column(CO.R3).Width = 5;
            sheet.Column(CO.R4).Width = 5;
            sheet.Column(CO.R5).Width = 5;
            sheet.Column(CO.R6).Width = 5;
            sheet.Column(CO.R7).Width = 5;
            sheet.Column(CO.R8).Width = 5;
            sheet.Column(CO.R9).Width = 5;
            sheet.Column(CO.R10).Width = 5;
            sheet.Column(CO.R11).Width = 5;
            sheet.Column(CO.R12).Width = 5;
        }
        // CreateCIVLReducedReportSheet
        public static void CreateCIVLReducedReportSheet(ExcelPackage package)
        {
            var sheet = package.Workbook.Worksheets.Add("RptRCIVL");
            sheet.Cells[2, CO.Rank].Value = "Rank";
            sheet.Cells[2, CO.PilotID].Value = "Pilot #";
            sheet.Cells[2, CO.FName].Value = "First Name";
            sheet.Cells[2, CO.LName].Value = "Last Name";
            sheet.Cells[2, CO.Nation].Value = "Nation";
            sheet.Cells[2, CO.Gender].Value = "Gender";
            sheet.Cells[2, CO.Glider].Value = "Glider";
            sheet.Cells[2, CO.Sponsor].Value = "Sponsor";
            sheet.Cells[2, CO.Score].Value = "Score";
            sheet.Column(CO.Rank).Width = 5;
            sheet.Column(CO.PilotID).Width = 7;
            sheet.Column(CO.FName).Width = 18;
            sheet.Column(CO.LName).Width = 18;
            sheet.Column(CO.Nation).Width = 7;
            sheet.Column(CO.Gender).Width = 7;
            sheet.Column(CO.Glider).Width = 12;
            sheet.Column(CO.Sponsor).Width = 18;
            sheet.Column(CO.Score).Width = 8;
        }
    }
}

