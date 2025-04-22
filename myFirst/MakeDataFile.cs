using System;
using System.IO;
using System.Windows.Forms;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace myFirst
{
    public static class DataFileGenerator
    {
        public static string CreateDataFilePath(out string selectedFolderPath)
        {
            selectedFolderPath = @"C:\\Accuracy_Comp_Data";

            if (!Directory.Exists(selectedFolderPath))
                Directory.CreateDirectory(selectedFolderPath);

            using FolderBrowserDialog folderBrowserDialog = new()
            {
                SelectedPath = selectedFolderPath,
                Description = "Choose a folder for your competition data file"
            };

            if (folderBrowserDialog.ShowDialog() == DialogResult.OK)
                selectedFolderPath = folderBrowserDialog.SelectedPath;

            return PromptForFileName(selectedFolderPath);
        }

        private static string PromptForFileName(string folderPath)
        {
            using var getTextForm = new GetText
            {
                Text = "Data File Name"
            };

            // Set the label text properly
            getTextForm.label1.Text = "Enter a file name (no extension):";

            getTextForm.ShowDialog();

            if (string.IsNullOrWhiteSpace(getTextForm.textBox1.Text))
                return string.Empty;

            string baseName = getTextForm.textBox1.Text;
            return Path.Combine(folderPath, baseName.EndsWith(".xlsx") ? baseName : baseName + ".xlsx");
        }


        public static void ConfigureDefaultSettings(string filePath, string folderPath)
        {
            using var getTextForm = new GetText
            {
                Text = "Competition Name"
            };

            getTextForm.label1.Text = "Enter the competition name:";
            getTextForm.ShowDialog();

            string competitionName = getTextForm.textBox1.Text;

            Properties.Settings.Default.WorkBook = filePath;
            Properties.Settings.Default.Folder = folderPath;
            Properties.Settings.Default.CompName = competitionName;
            Properties.Settings.Default.MaxTeamSize = 5;
            Properties.Settings.Default.ScoringTeamSize = 3;
            Properties.Settings.Default.MaxScore = 200;
            Properties.Settings.Default.MaxWindSpeed = 7;
            Properties.Settings.Default.BeaconPort = "COM3";
            Properties.Settings.Default.AMDPort = "COM4";
            Properties.Settings.Default.DCTimout = 7;
            Properties.Settings.Default.WindHistory = 30;
            Properties.Settings.Default.FirstPilot = 1;
            Properties.Settings.Default.ScrBrdFolder = "Scores";
            Properties.Settings.Default.CurrentRound = 1;
            Properties.Settings.Default.Save();
        }


        public static void CreateWorkbookStructure(string filePath)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using var package = new ExcelPackage(filePath);

            WorksheetBuilder.CreateTeamsSheet(package);
            WorksheetBuilder.CreatePilotsSheet(package);
            WorksheetBuilder.CreateJudgesSheet(package);
            WorksheetBuilder.CreateFlyingOrderSheet(package);
            WorksheetBuilder.CreateScoresSheet(package);
            WorksheetBuilder.CreateIndividualStandingSheet(package);
            WorksheetBuilder.CreateTeamStandingSheet(package);
            WorksheetBuilder.CreateFemaleStandingSheet(package);
            WorksheetBuilder.CreateJuniorStandingSheet(package);
            WorksheetBuilder.CreateMasterStandingSheet(package);
            WorksheetBuilder.CreateIndividualReportSheet(package);
            WorksheetBuilder.CreateCIVLOverallReportSheet(package);
            WorksheetBuilder.CreateCIVLReducedReportSheet(package);

            package.Save();

            MessageBox.Show("Workbook created. You can now use the import wizard or continue setup.",
                            "Workbook Created", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}


