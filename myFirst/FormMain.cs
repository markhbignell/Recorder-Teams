using CsvHelper;
using CsvHelper.Configuration;
using Microsoft.VisualBasic;
using Microsoft.VisualBasic.Logging;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using OxyPlot.Axes;
using OxyPlot.WindowsForms;
using OxyPlot;
using System;
using System.Drawing.Text;
using System.Globalization;
using System.IO.Ports;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static OfficeOpenXml.ExcelErrorValue;
using static System.Runtime.InteropServices.JavaScript.JSType;
using static System.Windows.Forms.DataFormats;
using System.Diagnostics;


namespace myFirst
{
    public partial class MainForm : Form
    {
        // Spreadsheet format classes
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
        

        // app folder
        public string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
        public string flagsDirectory = "";

        private readonly SerialPort p1 = new();
        private readonly SerialPort AnePort = new();
        private readonly SerialPort beaconPort = new();
        public System.Threading.Timer? timer;
        //public System.Threading.Timer dcTimer;
        public System.Threading.Timer? amdTimer;
        public System.Timers.Timer? tmr;
        //public System.Threading.Timer? aneTimer;
        //public ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        public ExcelPackage? package;

        private ExcelWorksheet? shtPilots;
        private ExcelWorksheet? shtCountry;
        private ExcelWorksheet? shtJudges;
        private ExcelWorksheet? shtIndStand;
        private ExcelWorksheet? shtTeamStanding;
        private ExcelWorksheet? shtFStanding;
        private ExcelWorksheet? shtJStanding;
        private ExcelWorksheet? shtMStanding;
        private ExcelWorksheet? shtFlyingOrder;
        private ExcelWorksheet? shtScoreHistory;
        private ExcelWorksheet? shtCIVLO;


        public FormIndStanding frmStanding = new();
        public FormTeamStanding frmTStanding = new();
        public FormFStanding frmFStanding = new();
        public FormMasterStanding frmMStanding = new();
        public FormJuniorStanding frmJStanding = new();
        public ManageFlagsForm frmManageFlags = new();
        public FormLanding frmLanding = new();
        public ManageLogoForm frmManageLogo = new();
        public FormJudgesDisplay frmJudgeDisplay = new();

        public GetText frmGetText = new();
        public int lastPilotNumber = 0;
        public bool redLED = false;
        public bool yellowLED = false;
        public bool dc = false;
        public bool dcPlaying = false;  // need to wait for amd to clear after dc
        public string AMDBuffer = "";
        public int AMDCode = 0;
        private readonly WindPlotForm windPlotForm = new();
        private readonly ToolTip toolTip1 = new();

        public MainForm()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            flagsDirectory = Path.Combine(appDirectory, "Flags");
            if (!Directory.Exists(flagsDirectory))
            {
                Directory.CreateDirectory(flagsDirectory);
            }
            frmStanding = new FormIndStanding();
            frmTStanding = new FormTeamStanding();
            frmFStanding = new FormFStanding();
            frmMStanding = new FormMasterStanding();
            frmJStanding = new FormJuniorStanding();
            frmLanding = new FormLanding();
            frmJudgeDisplay = new FormJudgesDisplay();
            frmGetText = new GetText();

            LoadSettings();
            this.Text = TxtCompName.Text;
            LoadToolTips();
            OpenWorkBook();

            LoadPilots();
            LoadCountries();
            LoadJudges();
            LoadIndividualTable();
            LoadTeamStanding();
            LoadFemaleStanding();
            LoadJuniorStanding();
            LoadMasterStanding();

            txtPilotNumber.Focus();
            comboStatus.Text = "Normal";

            amdTimer = new System.Threading.Timer(
                    e => ProcessSerial(),
                    null,
                    TimeSpan.Zero,
                    TimeSpan.FromSeconds(1));
            amdTimer.Change(Timeout.Infinite, Timeout.Infinite);

            tmr = new System.Timers.Timer
            {

                Interval = 7000,
                AutoReset = false
            };
            Compass.MaxWindSpeed = (int)SpnMaxWindSpeed.Value;
            

        }

        private void LoadToolTips()
        {
            toolTip1.AutoPopDelay = 5000;
            toolTip1.InitialDelay = 50;
            toolTip1.ReshowDelay = 500;
            toolTip1.ShowAlways = true;

            toolTip1.SetToolTip(this.TxtDataFile, "Database workbook - dbl-click to change");
            toolTip1.SetToolTip(this.SpnMaxTeamSize, "Maximum team size");
            toolTip1.SetToolTip(this.SpnNumToScore, "The number of pilots to score in each round");
            toolTip1.SetToolTip(this.SpnMaxScore, "The maximum score a pilot can get");
        }



        #region set flying order
        private void FlyingOrderToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (AreFlyingOrderSheetsLoaded())
            {
                if (ChkDrawByPilot.Checked)
                {

                    SetFlyingOrder();

                }
                else
                {
                    SetFlyingOrderByPilot();
                }
            }
        }
        private bool AreFlyingOrderSheetsLoaded()
        {
            return shtPilots != null && shtCountry != null && shtFlyingOrder != null &&
                   shtTeamStanding != null && shtIndStand != null && shtFStanding != null &&
                   shtJStanding != null && shtMStanding != null;
        }
        private void SetFlyingOrder()
        {
            if (!FlyingOrderHelpers.ConfirmFlyingOrderRecalculation("by country")) return;

            var countries = FlyingOrderHelpers.LoadCountries(shtCountry!).OrderBy(c => c.Draw).ToList();
            var pilots = FlyingOrderHelpers.LoadPilots(shtPilots!).OrderBy(p => p.Team).ThenBy(p => p.TeamPos).ToList();

            var orderedPilots = FlyingOrderHelpers.GenerateFlyingOrderByCountry(countries, pilots, (int)SpnMaxTeamSize.Value);

            // Write to the flying order sheet
            FlyingOrderHelpers.UpdateFlyingOrderSheet(orderedPilots, shtFlyingOrder!);

            // Update the team standings
            FlyingOrderHelpers.UpdateTeamStanding(countries, shtTeamStanding!);

            // Update individual & special standings
            FlyingOrderHelpers.UpdateIndividualStandings(orderedPilots, shtIndStand!);
            FlyingOrderHelpers.UpdateSpecialStandings(orderedPilots, shtFStanding!,shtJStanding!,shtMStanding!);

            // Save and reload
            FinalizeFlyingOrder();
        }

        private void SetFlyingOrderByPilot()
        {
            const int StartRow = 3;

            if (!FlyingOrderHelpers.ConfirmFlyingOrderRecalculation("by pilot")) return;

            if (shtPilots?.Cells[StartRow, Plts.DrawNo].Value?.ToString() == null)
            {
                MessageBox.Show("No Draw information.", "Flying order Creation Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                var allPilots = FlyingOrderHelpers.LoadPilots(shtPilots);

                var pilots = allPilots
                    .Where(p => !string.IsNullOrEmpty(p.Drawn) && int.TryParse(p.Drawn, out _))
                    .Select(p => new { Pilot = p, DrawnValue = int.Parse(p.Drawn ?? "0") })
                    .OrderBy(p => p.DrawnValue)
                    .Select(p => p.Pilot)
                    .ToList();

                if (pilots.Count == 0)
                {
                    MessageBox.Show("No valid pilot data available.", "Flying order Creation Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                FlyingOrderHelpers.UpdateFlyingOrderSheet(pilots, shtFlyingOrder!);
                FlyingOrderHelpers.UpdateIndividualStandings(pilots,shtIndStand!);
                FlyingOrderHelpers.UpdateSpecialStandings(pilots,shtFStanding!,shtJStanding!,shtMStanding!);
                FlyingOrderHelpers.UpdateTeamSheet(StartRow, shtCountry!, shtTeamStanding!);

                FinalizeFlyingOrder();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void FinalizeFlyingOrder()
        {
            if (SaveWorkbook() > 0)
            {
                LoadAllData();
                MessageBox.Show("Flying order has been completed.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        #endregion
        private void GetPilot(ExcelWorksheet shtF)
        {
            System.Diagnostics.Debug.Print("Searching......");

            if (!int.TryParse(txtPilotNumber.Text, out int pnum))
                return;

            int r = 3;
            while (shtF.Cells[r, FO.PilotID].Value != null)
            {
                if (int.TryParse(shtF.Cells[r, FO.PilotID].Value?.ToString(), out int id) && id == pnum)
                {
                    txtPilotName.Text = shtF.Cells[r, FO.Name].Value?.ToString() ?? "";
                    txtCountry.Text = shtF.Cells[r, FO.Team].Value?.ToString() ?? "";

                    string? nation = shtF.Cells[r, FO.Nation].Value?.ToString();
                    if (!string.IsNullOrEmpty(nation))
                    {
                        string flagPath = Path.Combine(flagsDirectory, nation + ".png");
                        if (File.Exists(flagPath))
                        {
                            using var flag = Image.FromFile(flagPath);
                            PicNation.Image = CreateThumbnail(flag, 110, 60);
                        }
                    }

                    chkFemale.Checked = shtF.Cells[r, FO.Gender].Value?.ToString() == "F";
                    chkJunior.Checked = shtF.Cells[r, FO.Junior].Value?.ToString() == "Y";
                    ChkMaster.Checked = shtF.Cells[r, FO.Master].Value?.ToString() == "Y";
                    break;
                }

                r++;
            }
        }

        private void ProcessSerial()
        {

            const int bufSize = 18;
            byte[] buf = new byte[bufSize];
            char[] tbuff = new char[8];
            string score = "";
            string wind = "";
            string wDir = "";
            string b = "";
            int a = 0;

            // each packet is 17 bytes so wait for a packet
            do
            {
                try
                {
                    a = p1.BytesToRead;
                }
                catch
                {
                    MessageBox.Show("Couldnt get bytes to read, AMD COM Lost", "COM Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    ChkAMD.Checked = false;

                }
            } while (a < 18);

            // read the packet
            try
            {
                int f = p1.Read(buf, 0, 18);
                System.Diagnostics.Debug.Print(f.ToString());
            }
            catch
            {
                MessageBox.Show("Couldnt Read, AMD COM Lost", "COM Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                ChkAMD.Checked = false;

            }


            // turn the byte array to string for processing
            for (int i = 1; i < 9; i++) { tbuff[i - 1] = Convert.ToChar(buf[i]); }
            b = new string(tbuff);

            // strip out the score 
            score = b[..2];
            if (b[0] == '-')  // amd waiting
            {
                score = b[..2];  // looks like this is not required
                this.Invoke(new MethodInvoker(() => dcPlaying = false)); // turn off dc tune
            }
            else
            {
                if (b[0] == 'F') { score = b.Substring(1, 1); } // single digit score
                else
                {
                    score = b[..2];
                }
            }
            wind = b.Substring(2, 3);
            wDir = b.Substring(5, 3);

            // check wind speed and set LEDs if required
            float fWind = Convert.ToSingle(wind) / 10;
            // update the user interface
            this.Invoke(new MethodInvoker(() => txtAMD.Text = score));
            this.Invoke(new MethodInvoker(() => txtWindSpeed.Text = Convert.ToString(fWind)));
            this.Invoke(new MethodInvoker(() => txtWindDirection.Text = wDir));
            if (p1.BytesToRead > 17) { p1.DiscardInBuffer(); }

        }
        #region load data
        private void LoadAllData()
        {
            // Data Loading
            LoadPilots();
            LoadCountries();
            LoadJudges();

            // Standings
            LoadIndividualTable();
            LoadFemaleStanding();
            LoadTeamStanding();
            LoadMasterStanding();
            LoadJuniorStanding();

            // UI Refresh
            frmTStanding.dgTeamStanding.Refresh();
            frmFStanding.dgFStanding.Refresh();
            frmStanding.DgStanding.Refresh();

        }
        private void LoadPilots()
        {
            dataGridPilots.Rows.Clear();

            // Cache all available flags
            var flagFiles = Directory.GetFiles(flagsDirectory, "*.png")
                                     .ToDictionary(
                                         f => Path.GetFileNameWithoutExtension(f),
                                         f => f,
                                         StringComparer.OrdinalIgnoreCase);

            int r = 3;
            while ((shtPilots?.Cells[r, Plts.Name].Value) != null)
            {
                var rowIndex = dataGridPilots.Rows.Add();

                string? name = shtPilots.Cells[r, Plts.Name].Value?.ToString();
                string? gender = shtPilots.Cells[r, Plts.Gender].Value?.ToString();
                string? team = shtPilots.Cells[r, Plts.Team].Value?.ToString();
                string? nation = shtPilots.Cells[r, Plts.Nation].Value?.ToString();
                object? pilotId = shtPilots.Cells[r, Plts.PilotID].Value;
                object? teamPos = shtPilots.Cells[r, Plts.TPos].Value;

                dataGridPilots["PilotNumber", rowIndex].Value = pilotId;
                dataGridPilots["PilotName", rowIndex].Value = name;
                dataGridPilots["Gender", rowIndex].Value = gender;
                dataGridPilots["Team", rowIndex].Value = team;
                dataGridPilots["Nation", rowIndex].Value = nation;
                dataGridPilots["TeamPosition", rowIndex].Value = teamPos;

                if (!string.IsNullOrEmpty(nation) && flagFiles.TryGetValue(nation, out string flagPath))
                {
                    using var img = Image.FromFile(flagPath);
                    dataGridPilots["theFlag", rowIndex].Value = CreateThumbnail(img, 30, 20);
                }

                r++;
            }
        }

        private void LoadIndividualTable()
        {
            frmStanding.DgStanding.Rows.Clear();
            lastPilotNumber = 1;

            int r = 3;
            while (shtIndStand?.Cells[r, 1].Value != null)
            {
                int gridRow = frmStanding.DgStanding.Rows.Add();

                var pilotID = shtIndStand.Cells[r, IS.PilotID].Value;
                frmStanding.DgStanding["Rank", gridRow].Value = shtIndStand.Cells[r, IS.Rank].Value?.ToString() ?? "";
                frmStanding.DgStanding["PilotNum", gridRow].Value = pilotID?.ToString() ?? "";

                if (int.TryParse(pilotID?.ToString(), out int pid) && pid > lastPilotNumber)
                    lastPilotNumber = pid;

                frmStanding.DgStanding["PilotName", gridRow].Value = shtIndStand.Cells[r, IS.Name].Value?.ToString() ?? "";
                frmStanding.DgStanding["Country", gridRow].Value = shtIndStand.Cells[r, IS.Team].Value?.ToString() ?? "";
                frmStanding.DgStanding["Team", gridRow].Value = shtIndStand.Cells[r, IS.Team].Value?.ToString() ?? "";
                frmStanding.DgStanding["Female", gridRow].Value = shtIndStand.Cells[r, IS.Gender].Value?.ToString() ?? "";
                frmStanding.DgStanding["Junior", gridRow].Value = shtIndStand.Cells[r, IS.Junior].Value?.ToString() ?? "";

                if (shtIndStand.Cells[r, IS.Score].Value != null)
                    frmStanding.DgStanding["Score", gridRow].Value = shtIndStand.Cells[r, IS.Score].Value;

                // Load R1 to R12 with a loop
                foreach (var (colIndex, round) in IS.Rounds.Select((col, i) => (col, i + 1)))
                {
                    var value = shtIndStand.Cells[r, colIndex].Value;

                    if (value != null && int.TryParse(value.ToString(), out int score))
                    {
                        frmStanding.DgStanding[$"R{round}", gridRow].Value = score;
                    }
                }

                r++;
            }

            frmStanding.DgStanding.Refresh();
        }
        public interface IStandingFormat
        {
            string SheetName { get; }
            int Rank { get; }
            int PilotID { get; }
            int Name { get; }
            int Team { get; }
            int Score { get; }
            List<int> Rounds { get; }
        }
        public class FSFormat : IStandingFormat
        {
            public string SheetName => "FemaleStanding";
            public int Rank => 1;
            public int PilotID => 2;
            public int Name => 3;
            public int Team => 4;
            public int Score => 5;
            public static int R1 => 6; public static int R2 => 7; public static int R3 => 8;
            public static int R4 => 9; public static int R5 => 10; public static int R6 => 11;
            public static int R7 => 12; public static int R8 => 13; public static int R9 => 14;
            public static int R10 => 15; public static int R11 => 16; public static int R12 => 17;

            public List<int> Rounds =>
            [
                R1, R2, R3, R4, R5, R6, R7, R8, R9, R10, R11, R12
            ];
        }
        
        public class MSFormat : IStandingFormat
        {
            public int Rank => 1;
            public int PilotID => 2;
            public int Name => 3;
            public int Team => 4;
            public int Score => 5;
            public string SheetName => "MasterStanding";

            public static int R1 => 6; public static int R2 => 7; public static int R3 => 8;
            public static int R4 => 9; public static int R5 => 10; public static int R6 => 11;
            public static int R7 => 12; public static int R8 => 13; public static int R9 => 14;
            public static int R10 => 15; public static int R11 => 16; public static int R12 => 17;


            public List<int> Rounds =>
            [
                R1, R2, R3, R4, R5, R6, R7, R8, R9, R10, R11, R12
            ];
        }
        public class JSFormat : IStandingFormat
        {
            public string SheetName => "JuniorStanding";
            public int Rank => 1;
            public int PilotID => 2;
            public int Name => 3;
            public int Team => 4;
            public int Score => 5;

            public static int R1 => 6; public static int R2 => 7; public static int R3 => 8;
            public static int R4 => 9; public static int R5 => 10; public static int R6 => 11;
            public static int R7 => 12; public static int R8 => 13; public static int R9 => 14;
            public static int R10 => 15; public static int R11 => 16; public static int R12 => 17;


            public List<int> Rounds =>
            [
                R1, R2, R3, R4, R5, R6, R7, R8, R9, R10, R11, R12
            ];
        }
        public static void LoadStandingGrid(DataGridView grid, ExcelWorksheet sheet, IStandingFormat format)
        {
            grid.Rows.Clear();
            int r = 3;

            while (sheet?.Cells[r, format.Name].Value != null)
            {
                int rowIndex = grid.Rows.Add();

                grid["Rank", rowIndex].Value = sheet.Cells[r, format.Rank].Value;
                grid["PilotNum", rowIndex].Value = sheet.Cells[r, format.PilotID].Value;
                grid["PilotName", rowIndex].Value = sheet.Cells[r, format.Name].Value?.ToString() ?? "";
                grid["Country", rowIndex].Value = sheet.Cells[r, format.Team].Value?.ToString() ?? "";

                var scoreCell = sheet.Cells[r, format.Score].Value;
                if (scoreCell != null && int.TryParse(scoreCell.ToString(), out int score))
                {
                    grid["Score", rowIndex].Value = score;
                }

                foreach (var (colIndex, round) in format.Rounds.Select((col, i) => (col, i + 1)))
                {
                    var roundValue = sheet.Cells[r, colIndex].Value;
                    if (roundValue != null && int.TryParse(roundValue.ToString(), out int roundScore))
                    {
                        grid[$"R{round}", rowIndex].Value = roundScore;
                    }
                }

                r++;
            }

            grid.Refresh();
        }
        private void LoadFemaleStanding()
        {
            LoadStandingGrid(frmFStanding.dgFStanding, shtFStanding!, new FSFormat());
        }

        private void LoadTeamStanding()
        {
            frmTStanding.dgTeamStanding.Rows.Clear();

            if (shtTeamStanding == null)
            {
                MessageBox.Show("Team Standing sheet is not available.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            int r = 3;

            while (shtTeamStanding.Cells[r, TS.Rank]?.Value != null)
            {
                string? teamName = shtTeamStanding.Cells[r, TS.Team]?.Value?.ToString();

                if (!string.IsNullOrEmpty(teamName) && !teamName.StartsWith("Indiv"))
                {
                    int rowIndex = frmTStanding.dgTeamStanding.Rows.Add();

                    frmTStanding.dgTeamStanding["Rank", rowIndex].Value = shtTeamStanding.Cells[r, TS.Rank]?.Value;
                    frmTStanding.dgTeamStanding["Country", rowIndex].Value = teamName;

                    foreach (var (colIndex, round) in TS.Rounds.Select((col, i) => (col, i + 1)))
                    {
                        var value = shtTeamStanding.Cells[r, colIndex].Value;
                        if (value != null && int.TryParse(value.ToString(), out int score))
                        {
                            frmTStanding.dgTeamStanding[$"R{round}", rowIndex].Value = score;
                        }
                    }

                    var totalScore = shtTeamStanding.Cells[r, TS.Score]?.Value;
                    if (totalScore != null && int.TryParse(totalScore.ToString(), out int scoreTotal))
                    {
                        frmTStanding.dgTeamStanding["Score", rowIndex].Value = scoreTotal;
                    }
                }

                r++;
            }

            frmTStanding.dgTeamStanding.Refresh();
        }


        private void LoadMasterStanding()
        {
            LoadStandingGrid(frmMStanding.dgMStanding, shtMStanding!, new MSFormat());
            
        }
        private void LoadJuniorStanding()
        {
            LoadStandingGrid(frmJStanding.dgJStanding, shtJStanding!, new JSFormat());
        }
        private void LoadCountries()
        {
            dataGridCountry.Rows.Clear();

            int r = 3;
            while (shtCountry?.Cells[r, Teams.Name].Value != null)
            {
                int rowIndex = dataGridCountry.Rows.Add();

                dataGridCountry["CName", rowIndex].Value = shtCountry.Cells[r, Teams.Name].Value?.ToString() ?? "";
                dataGridCountry["ShrtCode", rowIndex].Value = shtCountry.Cells[r, Teams.Nation].Value?.ToString() ?? "";

                var teamSize = shtCountry.Cells[r, Teams.TSize].Value;
                var drawn = shtCountry.Cells[r, Teams.Drawn].Value;

                if (teamSize != null && int.TryParse(teamSize.ToString(), out int size))
                    dataGridCountry["TeamSize", rowIndex].Value = size;

                if (drawn != null && int.TryParse(drawn.ToString(), out int draw))
                    dataGridCountry["Drawn", rowIndex].Value = draw;

                r++;
            }
        }

        private static Bitmap CreateThumbnail(Image originalImage, int width, int height)
        {
            Bitmap thumbnail = new(width, height);
            using (Graphics graphics = Graphics.FromImage(thumbnail))
            {
                graphics.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality;
                graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;

                float scale = Math.Min((float)width / originalImage.Width, (float)height / originalImage.Height);
                int scaledWidth = (int)(originalImage.Width * scale);
                int scaledHeight = (int)(originalImage.Height * scale);
                int offsetX = (width - scaledWidth) / 2;
                int offsetY = (height - scaledHeight) / 2;

                graphics.Clear(Color.Transparent); // Optional: fill background

                graphics.DrawImage(originalImage, offsetX, offsetY, scaledWidth, scaledHeight);
            }
            return thumbnail;
        }

        private void LoadJudges()
        {
            DataGridJudges.Rows.Clear();

            int r = 3;
            while (shtJudges?.Cells[r, Jdgs.Role].Value != null)
            {
                int rowIndex = DataGridJudges.Rows.Add();

                DataGridJudges["JName", rowIndex].Value = shtJudges.Cells[r, Jdgs.Name].Value?.ToString() ?? "";
                DataGridJudges["Role", rowIndex].Value = shtJudges.Cells[r, Jdgs.Role].Value?.ToString() ?? "";
                DataGridJudges["CIVL", rowIndex].Value = shtJudges.Cells[r, Jdgs.CivlId].Value?.ToString() ?? "";

                r++;
            }
        }

        #endregion
        private void OpenWorkBook()
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            if (!File.Exists(TxtDataFile.Text))
            {
                MessageBox.Show("We need to make a datafile, or use an old one. Do you wish to continue?",
                    "Warning - No Datafile", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                return;
            }

            package = new ExcelPackage(TxtDataFile.Text);

            shtPilots = GetSheet("Pilots");
            shtCountry = GetSheet(Teams.SheetName);
            shtJudges = GetSheet("Judges");
            shtIndStand = GetSheet("IndividualStanding");
            shtTeamStanding = GetSheet("TeamStanding");
            shtFStanding = GetSheet("FemaleStanding");
            shtJStanding = GetSheet("JuniorStanding");
            shtMStanding = GetSheet("MasterStanding");
            shtFlyingOrder = GetSheet("Order");
            shtScoreHistory = GetSheet("Scores");
            shtCIVLO = GetSheet("RptOCIVL");
        }

        private ExcelWorksheet? GetSheet(string sheetName)
        {
            return package?.Workbook.Worksheets.FirstOrDefault(ws => ws.Name == sheetName);
        }

        private void MakeADataFile()
        {
            string filePath = DataFileGenerator.CreateDataFilePath(out string selectedFolderPath);

            if (string.IsNullOrWhiteSpace(filePath))
            {
                MessageBox.Show("File name was not provided. Operation cancelled.",
                                "No File Name", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            TxtDataFile.Text = filePath;

            DataFileGenerator.ConfigureDefaultSettings(filePath, selectedFolderPath);

            theRound.Value = 1;
            LoadSettings();

            DataFileGenerator.CreateWorkbookStructure(filePath);

            Application.Restart();
        }
        #region AMD
        private void ChkAMD_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAMD.Checked)
            {
                try
                {
                    p1.PortName = TxtAMDPort.Text;
                    p1.BaudRate = 9600;
                    p1.Parity = Parity.None;
                    p1.StopBits = StopBits.One;
                    p1.DataBits = 8;
                    p1.Handshake = Handshake.None;

                    p1.Open();
                    //p1.DataReceived += p1_got_data;
                    amdTimer?.Change(TimeSpan.Zero, TimeSpan.FromSeconds(1));
                    timer?.Change(TimeSpan.Zero, TimeSpan.FromSeconds(5));
                    p1.DiscardInBuffer();
                }
                catch
                {
                    ChkAMD.Checked = false;
                    MessageBox.Show("AMD Port not found, Use Device Manager to find correct port", "AMD Port Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            if (ChkAMD.Checked == false)
            {
                //p1.DataReceived -= p1_got_data;
                //p1.DiscardInBuffer();
                amdTimer?.Change(Timeout.Infinite, Timeout.Infinite);
                timer?.Change(Timeout.Infinite, Timeout.Infinite);
                Thread.Sleep(300);
                p1.Close();

            }
        }





        private void StopDCTune(object sender, System.Timers.ElapsedEventArgs e)
        {
            if (dc)
            {
                WriteToBeacon("d");   // Turn off DC Tune
                dc = false;
                //dcTimer.Change(Timeout.Infinite, Timeout.Infinite);
                //MessageBox.Show("DC", "Progress Chaser", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        private bool WriteToBeacon(string command)
        {
            try
            {
                //MessageBox.Show("DC", "Progress Chaser", MessageBoxButtons.OK, MessageBoxIcon.Information);
                beaconPort.Write(command);
                beaconPort.DiscardOutBuffer();
                return true;
            }
            catch
            {
                MessageBox.Show("Beacon Port not found, check Beacon port", "Beacon Port Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
        #endregion
        private void PNum_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {

                if (txtPilotNumber.Text.Length >= 1)
                {
                    if (Convert.ToInt32(txtPilotNumber.Text) > lastPilotNumber)
                    {
                        MessageBox.Show("Pilot number too high!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtPilotNumber.Clear();
                    }
                    else
                    {
                        //find the pilot
                        int rowNumber = 0;
                        while (Convert.ToInt32(frmStanding.DgStanding[1, rowNumber].Value) != Convert.ToInt32(txtPilotNumber.Text))
                        { rowNumber++; }
                        //check if flown
                        if (frmStanding.DgStanding[7 + Convert.ToInt32(theRound.Value), rowNumber].Value == null)
                        {
                            if (shtFlyingOrder != null)
                                GetPilot(shtF: shtFlyingOrder);
                            txtScore.Focus();
                        }
                        else
                        {
                            MessageBox.Show("Pilot has already flown this round!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtPilotNumber.Clear();
                        }
                    }

                }

            }
        }
        private void DataGridPilots_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                // Validate row index and cell value
                if (e.RowIndex < 0 || dataGridPilots.Rows[e.RowIndex].Cells[1].Value == null)
                {
                    return; // Ignore header clicks or invalid rows
                }

                if (shtPilots != null && shtCountry != null && package != null)
                {
                    // Safely create and use FrmPilotDetails
                    using FrmPilotDetails frmPilotDetails = new(package, shtPilots, shtCountry)
                    {
                        PilotName = dataGridPilots.Rows[e.RowIndex].Cells[1].Value?.ToString() ?? string.Empty
                    };
                    frmPilotDetails.ShowDialog();
                    LoadPilots();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void PNum_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            const char Delete = (char)8;
            e.Handled = !Char.IsDigit(e.KeyChar) && e.KeyChar != Delete;
        }
        private void TxtScore_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //check pilot number
                if (txtScore.Text.Length >= 1)
                {
                    if (!chkReFlight.Checked)
                    {
                        frmLanding.PadLS.ClearAllShades();
                        frmJudgeDisplay.CtrlJudgePad.ClearAllShades();
                        ProcessAMDCode(Convert.ToInt32(txtScore.Text));
                        UpdateScore();
                        if (!string.IsNullOrEmpty(txtCountry.Text)
                            && !txtCountry.Text.StartsWith("Indiv"))
                        {
                            UpdateTeamScore();
                        }
                        UpdateFemaleScore();
                        UpdateJuniorScore();
                        UpdateMasterScore();
                        if (shtFlyingOrder != null)
                            UpdateLandingScore(shtF: shtFlyingOrder);
                    }
                    UpdateScoreDatabase();
                    if (ChkScoreBoard.Checked)
                    {
                        System.Threading.Thread.Sleep(1000);
                        UpdateScoreboardFile();
                        string TfileName = Path.Combine(TxtScrBrdFolder.Text, Path.GetFileName(TxtDataFile.Text));
                        File.Copy(TxtDataFile.Text, TfileName, true);
                    }
                    txtPilotNumber.Clear();
                    txtPilotName.Clear();
                    txtCountry.Clear();
                    txtScore.Clear();
                    chkFemale.Checked = false;
                    chkJunior.Checked = false;
                    ChkMaster.Checked = false;
                    chkReFlight.Checked = false;
                    txtNote.Clear();
                    comboStatus.Text = "Normal";
                    txtPilotNumber.Focus();

                }
                else { txtScore.Clear(); }
            }
        }
        private void ProcessAMDCode(int score)
        {
            if (score < 16 && RadPat.Checked)
            {
                switch (score)
                {
                    case 0:
                        ShadeAreas(score, 1); // Shades score only
                        break;
                    case 1:
                        ShadeAreas(score, 4); // Shades score to score + 3
                        break;
                    case 2:
                        ShadeAreas(score + 3, 4); // Shades score + 3 to score + 6
                        break;
                    case 3:
                        ShadeAreas(score + 6, 4); // Shades score + 6 to score + 9
                        break;
                    case > 3:
                        ShadeAreas(score + 9, 1); // Shades score + 9 only
                        break;
                }
            }
        }

        private void ShadeAreas(int start, int count)
        {
            for (int i = 0; i < count; i++)
            {
                int area = start + i;
                frmLanding.PadLS.ShadeArea(area);
                frmJudgeDisplay.CtrlJudgePad.ShadeArea(area);
            }
        }
        private void UpdateLandingScore(ExcelWorksheet shtF)
        {
            frmLanding.TxtLSPilot.Text = txtPilotName.Text;
            frmLanding.TxtLSNation.Text = txtCountry.Text;
            frmLanding.TxtLSScore.Text = txtScore.Text;
            frmJudgeDisplay.TxtJScore.Text = txtScore.Text;
            int r = 3;
            do
            {
                //find the pilot in the flying order to get the Pilot Number for the Nation
                if (Convert.ToInt32(shtF.Cells[r, FO.PilotID].Value) == Convert.ToInt32(txtPilotNumber.Text))
                {

                    break;
                }
                r++;
            } while (shtF.Cells[r, FO.PilotID].Value != null);
            foreach (string filePath in Directory.GetFiles(flagsDirectory, "*.png"))
            {
                string flagName = Path.GetFileNameWithoutExtension(filePath);
                if (flagName == shtF.Cells[r, FO.Nation].Value.ToString())
                {
                    Image flagImage = Image.FromFile(filePath);
                    Image thumbnail = CreateThumbnail(flagImage, 325, 180);
                    frmLanding.PicLSFlag.Image = thumbnail;

                    break;
                }
            }
        }
        private void UpdateScore()
        {
            //find the pilot
            int rowNumber = 0;
            while (Convert.ToInt32(frmStanding.DgStanding[1, rowNumber].Value) != Convert.ToInt32(txtPilotNumber.Text))
            { rowNumber++; }

            //update the standing form
            frmStanding.DgStanding[7 + Convert.ToInt32(theRound.Value), rowNumber].Value = txtScore.Text;
            //calculate the score
            int[] theScore = new int[12];
            for (int i = 0; i < theScore.Length; i++)
                theScore[i] = Convert.ToInt32(frmStanding.DgStanding[8 + i, rowNumber].Value);

            //update the app
            int calculatedScore;
            if (Convert.ToInt32(theRound.Value) >= 5)
            {
                calculatedScore = theScore.Sum() - theScore.Max();
            }
            else
            {
                calculatedScore = theScore.Sum();
            }
            //update the individual window
            frmStanding.DgStanding["Score", rowNumber].Value = calculatedScore;
            frmStanding.DgStanding.Refresh();
            //update the individual sheet
            //find the pilot
            int r = 3;
            while (shtIndStand?.Cells[r, IS.Name].Value != null)
            {
                if (Convert.ToInt32(shtIndStand.Cells[r, IS.PilotID].Value) == Convert.ToInt32(txtPilotNumber.Text))
                {
                    shtIndStand.Cells[r, IS.Score + Convert.ToInt32(theRound.Value)].Value = Convert.ToInt32(txtScore.Text);
                    shtIndStand.Cells[r, IS.Score].Value = calculatedScore;
                    SaveWorkbook();
                    break;
                }
                r += 1;
            }
        }
        public int SaveWorkbook()
        {
            if (IsFileLocked(TxtDataFile.Text))
            {
                MessageBox.Show("The workbook is open in another program. Please close it and try again.");
                return 0;
            }
            else
            {
                package?.Save();
                return 1;
            }
        }
        private static bool IsFileLocked(string filePath)
        {
            try
            {
                using var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                // If we can open the file with FileAccess.ReadWrite, it's not locked.
                return false;
            }
            catch (IOException)
            {
                // File is locked
                return true;
            }
        }
        private void UpdateScoreDatabase()
        {
            package?.Workbook.Calculate();
            int Row = Convert.ToInt32(shtScoreHistory?.Cells[1, 2].Value) + 3;
            if (shtScoreHistory != null)
            {
                shtScoreHistory.Cells[Row, 1].Value = DateTime.Today.ToShortDateString();
                shtScoreHistory.Cells[Row, 2].Value = DateTime.Now.ToString("T");
                shtScoreHistory.Cells[Row, 3].Value = Convert.ToInt32(txtPilotNumber.Text);
                shtScoreHistory.Cells[Row, 4].Value = txtPilotName.Text;
                shtScoreHistory.Cells[Row, 5].Value = txtCountry.Text;
                shtScoreHistory.Cells[Row, 6].Value = theRound.Value;
                shtScoreHistory.Cells[Row, 7].Value = Convert.ToInt32(txtScore.Text);

                if (ChkAMD.Checked)
                {
                    shtScoreHistory.Cells[Row, 8].Value = Convert.ToSingle(txtWindSpeed.Text);
                    shtScoreHistory.Cells[Row, 9].Value = Convert.ToInt32(txtWindDirection.Text);

                }
                if (chkReFlight.Checked)
                {
                    shtScoreHistory.Cells[Row, 10].Value = "Re-Flight";
                }
                shtScoreHistory.Cells[Row, 11].Value = comboStatus.Text;
                shtScoreHistory.Cells[Row, 12].Value = txtNote.Text;
            }
            SaveWorkbook();

        }
        private void UpdateScoreboardFile()
        {
            string fileName = Path.Combine(TxtScrBrdFolder.Text, "Score.txt");
            string tvar;
            if (chkReFlight.Checked)
            {
                tvar = "Reflight";
            }
            else
            {
                tvar = txtScore.Text;
            }
            //fileName = fileName.Replace(@"\", @"\\");
            var records = new List<ScoreRecord>
                {
                    new() {
                        Round = theRound.Value.ToString(),
                        PilotNum = txtPilotNumber.Text,
                        Pilot = txtPilotName.Text,
                        Country = txtCountry.Text,
                        Score = tvar }
                };
            //if the file does not exist write the headers then append
            if (File.Exists(fileName))
            {
                File.Delete(fileName);
            }

            // Write to a file.
            using var writer = new StreamWriter(fileName);
            using var csv = new CsvWriter(writer, CultureInfo.InvariantCulture);
            csv.WriteRecords(records);
        }
        private void UpdateFemaleScore()
        {
            if (chkFemale.Checked == true)
            {
                // update the app
                //find the pilot in the female standing sheet
                int rowNumberF = 0;
                while (Convert.ToInt32(frmFStanding.dgFStanding[1, rowNumberF].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumberF++; }
                //find the pilot in the Individual standing sheet
                int rowNumber = 0;
                while (Convert.ToInt32(frmStanding.DgStanding[1, rowNumber].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumber++; }
                //copy row to female sheet
                for (int i = 0; i < 12; i++)
                {
                    frmFStanding.dgFStanding[4 + i, rowNumberF].Value = frmStanding.DgStanding[7 + i, rowNumber].Value;
                }

                //update the female sheet
                //find the pilot
                int r = 3;
                while (shtFStanding?.Cells[r, FS.PilotID].Value != null)
                {
                    if (Convert.ToInt32(shtFStanding.Cells[r, FS.PilotID].Value) == Convert.ToInt32(txtPilotNumber.Text))
                    {
                        shtFStanding.Cells[r, FS.Score + Convert.ToInt32(theRound.Value)].Value = Convert.ToInt32(txtScore.Text);
                        shtFStanding.Cells[r, FS.Score].Value = frmStanding.DgStanding["Score", rowNumber].Value;
                        SaveWorkbook();
                        break;
                    }
                    r += 1;
                }
            }
        }
        private void UpdateJuniorScore()
        {
            if (chkJunior.Checked == true)
            {
                // update the app
                //find the pilot in the Junior standing sheet
                int rowNumberJ = 0;
                while (Convert.ToInt32(frmJStanding.dgJStanding[1, rowNumberJ].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumberJ++; }
                //find the pilot in the Individual standing sheet
                int rowNumber = 0;
                while (Convert.ToInt32(frmStanding.DgStanding[1, rowNumber].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumber++; }
                //copy row to Junor sheet
                for (int i = 0; i < 12; i++)
                {
                    frmJStanding.dgJStanding[4 + i, rowNumberJ].Value = frmStanding.DgStanding[7 + i, rowNumber].Value;
                }

                //update the jUNIOR sheet
                //find the pilot
                int r = 3;
                while (shtJStanding?.Cells[r, FS.PilotID].Value != null)
                {
                    if (Convert.ToInt32(shtJStanding.Cells[r, FS.PilotID].Value) == Convert.ToInt32(txtPilotNumber.Text))
                    {
                        shtJStanding.Cells[r, FS.Score + Convert.ToInt32(theRound.Value)].Value = Convert.ToInt32(txtScore.Text);
                        shtJStanding.Cells[r, FS.Score].Value = frmStanding.DgStanding["Score", rowNumber].Value;
                        SaveWorkbook();
                        break;
                    }
                    r += 1;
                }
            }
        }
        private void UpdateMasterScore()
        {
            if (ChkMaster.Checked == true)
            {
                // update the app
                //find the pilot in the Master standing sheet
                int rowNumberM = 0;
                while (Convert.ToInt32(frmMStanding.dgMStanding[1, rowNumberM].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumberM++; }
                //find the pilot in the Individual standing sheet
                int rowNumber = 0;
                while (Convert.ToInt32(frmStanding.DgStanding[1, rowNumber].Value) != Convert.ToInt32(txtPilotNumber.Text))
                { rowNumber++; }
                //copy row to female sheet
                for (int i = 0; i < 12; i++)
                {
                    frmMStanding.dgMStanding[4 + i, rowNumberM].Value = frmStanding.DgStanding[7 + i, rowNumber].Value;
                }

                //update the Master sheet
                //find the pilot
                int r = 3;
                while (shtMStanding?.Cells[r, FS.PilotID].Value != null)
                {
                    if (Convert.ToInt32(shtMStanding.Cells[r, FS.PilotID].Value) == Convert.ToInt32(txtPilotNumber.Text))
                    {
                        shtMStanding.Cells[r, FS.Score + Convert.ToInt32(theRound.Value)].Value = Convert.ToInt32(txtScore.Text);
                        shtMStanding.Cells[r, FS.Score].Value = frmStanding.DgStanding["Score", rowNumber].Value;
                        SaveWorkbook();
                        break;
                    }
                    r += 1;
                }
            }
        }
        private void UpdateTeamScore()
        {
            try
            {
                int calculatedScore = CalculateTeamScore();
                int dgPos = UpdateTeamStanding(calculatedScore);
                UpdateSpreadsheet(calculatedScore, dgPos);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private int CalculateTeamScore()
        {
            int rnd = Convert.ToInt32(theRound.Value);
            List<int> scores = [];

            // Collect scores for the team
            for (int i = 0; i < frmStanding.DgStanding.RowCount; i++)
            {
                if (frmStanding.DgStanding["Team", i]?.Value?.ToString() == txtCountry.Text)
                {
                    var cellValue = frmStanding.DgStanding[7 + rnd, i]?.Value;
                    if (cellValue != null)
                    {
                        scores.Add(Convert.ToInt32(cellValue));
                    }
                }
            }

            // Sort scores and sum the lowest `numToCount` scores
            scores.Sort();
            int numToCount = (int)SpnNumToScore.Value;
            return scores.Take(numToCount).Sum();
        }
        private int UpdateTeamStanding(int calculatedScore)
        {
            int tscore = 0;
            int rnd = Convert.ToInt32(theRound.Value);
            int dgPos = -1;

            // Update DataGridView for team standings
            for (int i = 0; i < frmTStanding.dgTeamStanding.RowCount; i++)
            {
                if (frmTStanding.dgTeamStanding["Country", i]?.Value?.ToString() == txtCountry.Text)
                {
                    frmTStanding.dgTeamStanding[2 + rnd, i].Value = calculatedScore;

                    // Calculate total score
                    for (int j = 0; j < 12; j++)
                    {
                        tscore += Convert.ToInt32(frmTStanding.dgTeamStanding[3 + j, i]?.Value ?? 0);
                    }
                    frmTStanding.dgTeamStanding["Score", i].Value = tscore;
                    frmTStanding.dgTeamStanding.Refresh();
                    dgPos = i;
                    break;
                }
            }
            return dgPos;
        }
        private void UpdateSpreadsheet(int calculatedScore, int dgPos)
        {
            int rnd = Convert.ToInt32(theRound.Value);
            //int tscore = 0;

            // Update the spreadsheet
            int r = 3;
            while (shtTeamStanding?.Cells[r, TS.Team]?.Value?.ToString() != null)
            {
                if (shtTeamStanding.Cells[r, TS.Team]?.Value?.ToString() == txtCountry.Text)
                {
                    shtTeamStanding.Cells[r, TS.Score + rnd].Value = calculatedScore;
                    shtTeamStanding.Cells[r, TS.Score].Value = frmTStanding.dgTeamStanding["Score", dgPos].Value;
                    SaveWorkbook();
                    break;
                }
                r++;
            }
        }
        private void TxtScore_KeyPress(object sender, KeyPressEventArgs e)
        {
            const char Delete = (char)8;
            e.Handled = !Char.IsDigit(e.KeyChar) && e.KeyChar != Delete;
        }
        #region Settings
        private void LoadSettings()
        {
            TxtDataFile.Text = Properties.Settings.Default.WorkBook;
            //TxtFolder.Text = Properties.Settings.Default.Folder;
            SpnMaxTeamSize.Value = Properties.Settings.Default.MaxTeamSize;
            SpnNumToScore.Value = Properties.Settings.Default.ScoringTeamSize;
            SpnMaxScore.Value = Properties.Settings.Default.MaxScore;
            TxtCompName.Text = Properties.Settings.Default.CompName;
            SpnMaxWindSpeed.Value = Properties.Settings.Default.MaxWindSpeed;
            TxtAMDPort.Text = Properties.Settings.Default.AMDPort;
            TxtWPort.Text = Properties.Settings.Default.WindPort;
            SpnWindHistory.Value = Properties.Settings.Default.WindHistory;
            SpnFirstPilotNumber.Value = Properties.Settings.Default.FirstPilot;
            TxtScrBrdFolder.Text = Properties.Settings.Default.ScrBrdFolder;
            theRound.Value = Properties.Settings.Default.CurrentRound;
            SpnLastTeamRound.Value = Properties.Settings.Default.LastTeamRound;
            SpnJuniorAge.Value = Properties.Settings.Default.JuniorAge;
            SpnMasterAge.Value = Properties.Settings.Default.MasterAge;
            SpnRoundsCompleted.Value = Properties.Settings.Default.RoundsDone;
            ChkDrawByPilot.Checked = Properties.Settings.Default.DrawByPilot;
            if (Properties.Settings.Default.PadType)
            {
                RadPat.Checked = Properties.Settings.Default.PadType;
                RadWeck.Checked = false;
            }
            else
            {
                RadWeck.Checked = true;
                RadPat.Checked = false;
            }
            frmManageLogo.SpnCLSW.Value = Properties.Settings.Default.LCSW;
            frmManageLogo.SpnCLSH.Value = Properties.Settings.Default.LCSH;
            frmManageLogo.SpnL1SW.Value = Properties.Settings.Default.PLogo1_Width;
            frmManageLogo.SpnL1SH.Value = Properties.Settings.Default.PLogo1_Height;
            frmManageLogo.SpnL2SW.Value = Properties.Settings.Default.PLogo2_Width;
            frmManageLogo.SpnL2SH.Value = Properties.Settings.Default.PLogo2_Height;
            frmManageLogo.SpnL3SW.Value = Properties.Settings.Default.PLogo3_Width;
            frmManageLogo.SpnL3SH.Value = Properties.Settings.Default.PLogo3_Height;
            frmManageLogo.SpnL4SW.Value = Properties.Settings.Default.PLogo4_Width;
            frmManageLogo.SpnL4SH.Value = Properties.Settings.Default.PLogo4_Height;
            frmManageLogo.SpnL5SW.Value = Properties.Settings.Default.PLogo5_Width;
            frmManageLogo.SpnL5SH.Value = Properties.Settings.Default.PLogo5_Height;
            frmManageLogo.SpnL6SW.Value = Properties.Settings.Default.PLogo6_Width;
            frmManageLogo.SpnL6SH.Value = Properties.Settings.Default.PLogo6_Height;
            frmManageLogo.SpnL7SW.Value = Properties.Settings.Default.PLogo7_Width;
            frmManageLogo.SpnL7SH.Value = Properties.Settings.Default.PLogo7_Height;
            frmManageLogo.SpnL8SW.Value = Properties.Settings.Default.PLogo8_Width;
            frmManageLogo.SpnL8SH.Value = Properties.Settings.Default.PLogo8_Height;
        }
        private void RadPat_CheckedChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PadType = RadPat.Checked;
            Properties.Settings.Default.Save();
        }
        private void ChkDrawByPilot_CheckedChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.DrawByPilot = ChkDrawByPilot.Checked;
            Properties.Settings.Default.Save();
            if (ChkDrawByPilot.Checked)
            {
                ChkDrawByPilot.Text = "Draw by Pilot";
            }
            else
            {
                ChkDrawByPilot.Text = "Draw by Team";
            }
        }
        private void SpnMasterAge_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.MasterAge = Convert.ToInt32(SpnMasterAge.Value);
            Properties.Settings.Default.Save();
        }
        private void SpnMaxTeamSize_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.MaxTeamSize = Convert.ToInt32(SpnMaxTeamSize.Value);
            Properties.Settings.Default.Save();
        }
        private void SpnNumToScore_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.ScoringTeamSize = Convert.ToInt32(SpnNumToScore.Value);
            Properties.Settings.Default.Save();
        }
        private void SpnMaxScore_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.MaxScore = Convert.ToInt32(SpnMaxScore.Value);
            Properties.Settings.Default.Save();
        }
        private void TxtCompName_TextChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.CompName = TxtCompName.Text;
            Properties.Settings.Default.Save();
            this.Text = TxtCompName.Text;
        }
        private void TxtAMDPort_TextChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.AMDPort = TxtAMDPort.Text;
            Properties.Settings.Default.Save();
        }
        private void SpnJuniorAge_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.JuniorAge = (int)SpnJuniorAge.Value;
            Properties.Settings.Default.Save();
        }
        #endregion
        private void DataGridCountry_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return; // Ensure valid row index

            if (shtCountry != null && package != null)
            {
                try
                {
                    // Initialize the country details form
                    FrmCountryDetails frmCountryDetails = new(wb: package, shtCountry)
                    {
                        add = false
                    };

                    // Populate the form fields from the selected row
                    var selectedRow = dataGridCountry.Rows[e.RowIndex];
                    frmCountryDetails.TxtName.Text = selectedRow.Cells[0]?.Value?.ToString() ?? string.Empty;
                    frmCountryDetails.TxtSName.Text = selectedRow.Cells[1]?.Value?.ToString() ?? string.Empty;
                    frmCountryDetails.SpnTeamSize.Value = ConvertToDecimalSafe(selectedRow.Cells[2]?.Value);
                    frmCountryDetails.SpnDrawn.Value = ConvertToDecimalSafe(selectedRow.Cells[3]?.Value);

                    // Show the form modally and refresh countries after closing
                    frmCountryDetails.ShowDialog();
                    LoadCountries();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"An error occurred while opening country details: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
        private static decimal ConvertToDecimalSafe(object? value)
        {
            return decimal.TryParse(value?.ToString(), out decimal result) ? result : 0;
        }
        private void IndividualStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (individualStandingToolStripMenuItem.Checked == true)
            {
                frmStanding.Show();
            }
            else
            {
                frmStanding.Hide();
            }
        }
        private void FemaleStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (femaleStandingToolStripMenuItem.Checked == true)
            {
                frmFStanding.Show();
            }
            else
            {
                frmFStanding.Hide();
            }
        }
        private void TeamStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (teamStandingToolStripMenuItem.Checked == true)
            {
                frmTStanding.Show();
            }
            else
            {
                frmTStanding.Hide();
            }
        }
        private void JuniorStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (juniorStandingToolStripMenuItem.Checked == true)
            {
                frmJStanding.Show();
            }
            else
            {
                frmJStanding.Hide();
            }
        }
        private void MasterStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (masterStandingToolStripMenuItem.Checked == true)
            {
                frmMStanding.Show();
            }
            else
            {
                frmMStanding.Hide();
            }
        }
        private void TxtNote_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                MessageBox.Show("Remember to go back to Score to update system", "Hint", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtScore.Focus();
            }
        }
        private void ChkReFlight_CheckStateChanged(object sender, EventArgs e)
        {
            txtScore.Focus();
        }
        private void ComboStatus_TextChanged(object sender, EventArgs e)
        {
            txtScore.Focus();
        }
        private void BtnAddCountry_Click(object sender, EventArgs e)
        {
            if (shtCountry != null)
            {
                shtCountry.Cells["B1"].Formula = "counta(A3:A100)";
                package?.Workbook.Calculate();
                int rows = Convert.ToInt32(shtCountry.Cells["B1"].Value);

                if (package != null)
                {
                    using FrmCountryDetails frmCountryDetails = new(wb: package, countrySheet: shtCountry);

                    frmCountryDetails.add = true;
                    var ret = frmCountryDetails.ShowDialog();

                    if (ret == DialogResult.OK)
                    {
                        shtCountry.Cells[rows + 3, Teams.Name].Value = frmCountryDetails.TxtName.Text;
                        shtCountry.Cells[rows + 3, Teams.Nation].Value = frmCountryDetails.TxtSName.Text;
                        shtCountry.Cells[rows + 3, Teams.TSize].Value = Convert.ToInt32(frmCountryDetails.SpnTeamSize.Value);
                        shtCountry.Cells[rows + 3, Teams.Drawn].Value = Convert.ToInt32(frmCountryDetails.SpnDrawn.Value);
                        SaveWorkbook();
                        LoadCountries();
                    }
                }
            }
        }
        private void BtnDeleteCountry_Click(object sender, EventArgs e)
        {
            if (dataGridCountry.CurrentCell == null || shtCountry == null)
            {
                MessageBox.Show("No country selected or the country sheet is unavailable.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                int rowIndex = dataGridCountry.CurrentCell.RowIndex;
                string? countryName = dataGridCountry.Rows[rowIndex].Cells[1]?.Value?.ToString();

                if (string.IsNullOrEmpty(countryName))
                {
                    MessageBox.Show("Invalid country selected.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DialogResult dr = MessageBox.Show(
                    $"Are you sure you want to delete the country: {countryName}?",
                    "Delete Country",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (dr == DialogResult.Yes)
                {
                    int sheetRow = FindCountryRow(countryName);

                    if (sheetRow > 0)
                    {
                        shtCountry.DeleteRow(sheetRow); // Delete the row in the sheet
                        SaveWorkbook(); // Save changes
                        LoadCountries(); // Refresh the grid
                        MessageBox.Show($"Country '{countryName}' deleted successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"Country '{countryName}' not found in the sheet.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while deleting the country: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private int FindCountryRow(string countryName)
        {
            if (shtCountry == null)
            {
                throw new InvalidOperationException("Country sheet is not initialized.");
            }

            if (string.IsNullOrEmpty(countryName))
            {
                throw new ArgumentException("Country name cannot be null or empty.", nameof(countryName));
            }

            int row = 2; // Assuming row 2 is the start of data
            while (shtCountry.Cells[row, 2]?.Value != null)
            {
                string? sheetCountryName = shtCountry.Cells[row, 2]?.Value?.ToString();
                if (string.Equals(sheetCountryName, countryName, StringComparison.OrdinalIgnoreCase))
                {
                    return row; // Found the matching row
                }
                row++;
            }

            return -1; // Not found
        }
        private void BtnAddPilot_Click(object sender, EventArgs e)
        {
            if (shtPilots != null)
            {
                if (shtCountry != null && package != null)
                {
                    using FrmPilotDetails FrmPilotDetails = new(package, shtPilots, shtCountry);
                    FrmPilotDetails.add = true;
                    FrmPilotDetails.ShowDialog();
                    SaveWorkbook();
                    LoadAllData();
                    FrmPilotDetails.add = false;

                }
            }
        }
        private void BtnDeletePilot_Click(object sender, EventArgs e)
        {
            if (dataGridPilots.CurrentCell == null || shtPilots == null)
            {
                MessageBox.Show("No pilot selected or the pilots sheet is unavailable.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                int rowIndex = dataGridPilots.CurrentCell.RowIndex;
                string? pilotName = dataGridPilots.Rows[rowIndex].Cells[1]?.Value?.ToString();

                if (string.IsNullOrEmpty(pilotName))
                {
                    MessageBox.Show("Invalid pilot selected.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DialogResult dr = MessageBox.Show(
                    $"Are you sure you want to delete the pilot: {pilotName}?",
                    "Delete Pilot",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (dr == DialogResult.Yes)
                {
                    int sheetRow = FindPilotRow(pilotName);

                    if (sheetRow > 0)
                    {
                        shtPilots.DeleteRow(sheetRow); // Delete the row in the pilots sheet
                        SaveWorkbook(); // Save changes
                        LoadPilots(); // Refresh the pilots grid
                        MessageBox.Show($"Pilot '{pilotName}' deleted successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"Pilot '{pilotName}' not found in the sheet.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while deleting the pilot: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private int FindPilotRow(string pilotName)
        {
            if (shtPilots == null)
            {
                throw new InvalidOperationException("Pilots sheet is not initialized.");
            }

            int row = 2; // Assuming row 2 is the start of data
            while (shtPilots.Cells[row, Plts.Name]?.Value != null)
            {
                string? sheetPilotName = shtPilots.Cells[row, Plts.Name]?.Value?.ToString();
                if (string.Equals(sheetPilotName, pilotName, StringComparison.OrdinalIgnoreCase))
                {
                    return row; // Found the matching row
                }
                row++;
            }
            return -1; // Not found
        }
        private void BtnAddJudge_Click(object sender, EventArgs e)
        {
            BtnAddJudge_Click(package);
        }
        private void BtnAddJudge_Click(ExcelPackage? package)
        {
            if (shtJudges != null && package != null)
            {
                shtJudges.Cells["B1"].Formula = "counta(A3:A100)";
                package?.Workbook.Calculate();
                int rows = Convert.ToInt32(shtJudges.Cells["B1"].Value);

                if (package != null)
                {
                    using FrmJudgeDetails frmJudgeDetails = new(wb: package, judgeSheet: shtJudges);
                    frmJudgeDetails.add = true;
                    var ret = frmJudgeDetails.ShowDialog();
                    if (ret == DialogResult.OK)
                    {
                        shtJudges.Cells[rows + 3, Jdgs.Name].Value = frmJudgeDetails.TxtJudgeName.Text;
                        shtJudges.Cells[rows + 3, Jdgs.Role].Value = frmJudgeDetails.ComboRole.Text;
                        if (Regex.IsMatch(frmJudgeDetails.TxtCIVL.Text, @"^\d+$"))
                            shtJudges.Cells[rows + 3, Jdgs.CivlId].Value = Convert.ToInt32(frmJudgeDetails.TxtCIVL.Text);
                        else
                            shtJudges.Cells[rows + 3, Jdgs.CivlId].Value = 999999;

                        SaveWorkbook();
                        LoadJudges();
                    }
                }
            }
        }
        private void BtnDeleteJudge_Click(object sender, EventArgs e)
        {
            if (DataGridJudges.CurrentCell == null || shtJudges == null)
            {
                MessageBox.Show("No judge selected or the judges sheet is unavailable.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                int rowIndex = DataGridJudges.CurrentCell.RowIndex;
                string? judgeName = DataGridJudges.Rows[rowIndex].Cells[0]?.Value?.ToString();

                if (string.IsNullOrEmpty(judgeName))
                {
                    MessageBox.Show("Invalid judge selected.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DialogResult dr = MessageBox.Show(
                    $"Are you sure you want to delete the judge: {judgeName}?",
                    "Delete Judge",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning);

                if (dr == DialogResult.Yes)
                {
                    int sheetRow = FindJudgeRow(judgeName);

                    if (sheetRow > 0)
                    {
                        shtJudges.DeleteRow(sheetRow); // Delete the row in the judges sheet
                        SaveWorkbook(); // Save changes
                        LoadJudges(); // Refresh the judges grid
                        MessageBox.Show($"Judge '{judgeName}' deleted successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"Judge '{judgeName}' not found in the sheet.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while deleting the judge: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private int FindJudgeRow(string judgeName)
        {
            if (shtJudges == null)
            {
                throw new InvalidOperationException("Judges sheet is not initialized.");
            }

            int row = 2; // Assuming row 2 is the start of data
            while (shtJudges.Cells[row, Jdgs.Name]?.Value != null)
            {
                string? sheetJudgeName = shtJudges.Cells[row, Jdgs.Name]?.Value?.ToString();
                if (string.Equals(sheetJudgeName, judgeName, StringComparison.OrdinalIgnoreCase))
                {
                    return row; // Found the matching row
                }
                row++;
            }
            return -1; // Not found
        }
        private void CheckToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MakeADataFile();
        }
        private void DataGridJudges_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            // Ensure the package and judge sheet are initialized
            if (package == null || shtJudges == null)
            {
                MessageBox.Show("Judges data is not available.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // Validate the selected row
            if (e.RowIndex < 0 || e.RowIndex >= DataGridJudges.Rows.Count)
            {
                MessageBox.Show("Invalid judge selection.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                // Initialize the Judge Details form
                FrmJudgeDetails frmJudgeDetails = new(wb: package, judgeSheet: shtJudges)
                {
                    add = false // Indicate this is an edit operation
                };

                // Populate the form fields
                frmJudgeDetails.ComboRole.Items.Clear();
                frmJudgeDetails.TxtJudgeName.Text = DataGridJudges.Rows[e.RowIndex].Cells[0]?.Value?.ToString() ?? string.Empty;
                frmJudgeDetails.ComboRole.Text = DataGridJudges.Rows[e.RowIndex].Cells[1]?.Value?.ToString() ?? string.Empty;
                frmJudgeDetails.TxtCIVL.Text = DataGridJudges.Rows[e.RowIndex].Cells[2]?.Value?.ToString() ?? string.Empty;

                // Show the form modally
                frmJudgeDetails.ShowDialog();

                // Reload the judges list
                LoadJudges();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while opening judge details: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ExitToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Close();
        }
        private void SpnRoundsCompleted_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.RoundsDone = (int)SpnRoundsCompleted.Value;
            Properties.Settings.Default.Save();
        }
        private void SpnLastTeamRound_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LastTeamRound = (int)SpnLastTeamRound.Value;
            Properties.Settings.Default.Save();
        }
        private void SpnMaxWindSpeed_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.MaxWindSpeed = (int)SpnMaxWindSpeed.Value;
            Properties.Settings.Default.Save();
            Compass.MaxWindSpeed = (int)SpnMaxWindSpeed.Value;
        }
        private void SpnWindHistory_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.WindHistory = (int)SpnWindHistory.Value;
            Properties.Settings.Default.Save();
        }
        private void SpnFirstPilotNumber_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.FirstPilot = (int)SpnFirstPilotNumber.Value;
            Properties.Settings.Default.Save();
        }
        private void BtnEndRound_Click(object sender, EventArgs e)
        {
            int maxScore = (int)SpnMaxScore.Value;
            int minTeamSize = (int)SpnNumToScore.Value;
            int currentRound = (int)theRound.Value;

            if (shtTeamStanding != null && shtCountry != null)
            {
                // Check if the round is already cleaned
                if ((string)shtTeamStanding.Cells[1, 3 + currentRound].Value == "C")
                {
                    MessageBox.Show("This round has already been Cleaned!", "Round Cleaned!", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Confirm end of round
                DialogResult dr = MessageBox.Show("Are you sure you want to end the round? The team scores will be edited.",
                    "End of Round Cleanup", MessageBoxButtons.YesNo);

                if (dr == DialogResult.Yes)
                {
                    // Process each team
                    for (int row = 3; shtCountry.Cells[row, Teams.Name]?.Value != null; row++)
                    {
                        int teamSize = Convert.ToInt32(shtCountry.Cells[row, Teams.TSize]?.Value ?? 0);

                        if (teamSize < minTeamSize)
                        {
                            string? teamName = shtCountry.Cells[row, Teams.Name]?.Value as string;

                            if (!string.IsNullOrEmpty(teamName) && !teamName.StartsWith("Indiv"))
                            {
                                // Locate the team in the standings
                                int teamRow = FindTeamRow(teamName);

                                if (teamRow > 0)
                                {
                                    // Calculate the additional score needed
                                    int additionalScore = (minTeamSize - teamSize) * maxScore;

                                    // Update the scores in the standings
                                    AddMaxScoresToTeam(teamRow, additionalScore, currentRound);
                                }
                            }
                        }
                    }

                    // Mark the round as cleaned
                    shtTeamStanding.Cells[1, 3 + currentRound].Value = "C";

                    // Save changes and reload standings
                    SpnRoundsCompleted.Value = currentRound;
                    SaveWorkbook();
                    LoadTeamStanding();
                }
            }
        }
        private int FindTeamRow(string teamName)
        {
            if (shtTeamStanding == null)
                return -1; // Sheet is not initialized

            for (int row = 3; shtTeamStanding.Cells[row, TS.Team]?.Value != null; row++)
            {
                if (string.Equals(shtTeamStanding.Cells[row, TS.Team]?.Value?.ToString(), teamName, StringComparison.OrdinalIgnoreCase))
                {
                    return row; // Found the matching team row
                }
            }
            return -1; // Team not found
        }
        private void AddMaxScoresToTeam(int teamRow, int additionalScore, int currentRound)
        {
            if (shtTeamStanding == null)
                throw new InvalidOperationException("The team standings sheet is not initialized.");

            // Ensure the row exists
            if (shtTeamStanding.Cells[teamRow, 3] == null || shtTeamStanding.Cells[teamRow, 3 + currentRound] == null)
                throw new ArgumentOutOfRangeException(nameof(teamRow), "Specified team row is invalid or does not exist.");

            try
            {
                // Update total score
                int currentTotal = Convert.ToInt32(shtTeamStanding.Cells[teamRow, TS.Score]?.Value ?? 0);
                shtTeamStanding.Cells[teamRow, TS.Score].Value = currentTotal + additionalScore;

                // Update round-specific score
                int currentRoundScore = Convert.ToInt32(shtTeamStanding.Cells[teamRow, 3 + currentRound]?.Value ?? 0);
                shtTeamStanding.Cells[teamRow, 3 + currentRound].Value = currentRoundScore + additionalScore;
            }
            catch (FormatException ex)
            {
                throw new InvalidCastException("A cell value is not a valid integer.", ex);
            }
            catch (Exception ex)
            {
                throw new Exception("An unexpected error occurred while updating team scores.", ex);
            }
        }
        private void TxtAMD_TextChanged(object sender, EventArgs e)
        {

            if (txtAMD.Text[..1] != "-")
            {
                if (Convert.ToInt32(txtAMD.Text) == 0)
                {
                    if (tmr != null) tmr.Enabled = true;

                }
            }

        }
        private void TheRound_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.CurrentRound = (int)theRound.Value;
            Properties.Settings.Default.Save();
        }
        private void BtnChangeScrbrdFolder_Click(object sender, EventArgs e)
        {
            if (sender is not null)
            {
                using FolderBrowserDialog dlg = new();
                dlg.Description = "Select a folder";
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    TxtScrBrdFolder.Text = @dlg.SelectedPath;
                    //txtDataFile.Text = Path.GetFileName(dialog.FileName);
                    if (dlg.SelectedPath != null)
                    {
                        Properties.Settings.Default.ScrBrdFolder = dlg.SelectedPath;
                        Properties.Settings.Default.Save();
                    }
                }
            }
            else
            {
                throw new ArgumentNullException(nameof(sender));
            }
        }
        private void TxtDataFile_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            ChangeFolder();
        }
        private void ChangeFolder()
        {
            // get the competition folder location
            OpenFileDialog dialog = new()
            {
                InitialDirectory = @"C:\"
            };
            if (dialog.ShowDialog() == DialogResult.OK)
            {
                TxtDataFile.Text = dialog.FileName;
                Properties.Settings.Default.WorkBook = TxtDataFile.Text;
                Properties.Settings.Default.Save();
                //the workbook may have changed so we have to re-start
                MessageBox.Show("To change the Workbook we must re-start the application", "Workbook Changed", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Application.Restart();
            }
        }
        private void BtnChangeDatafile_Click(object sender, EventArgs e)
        {
            ChangeFolder();
        }
        private void ChkScoreBoard_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkScoreBoard.Checked == true)
            {
                label26.Visible = true;
                TxtScrBrdFolder.Visible = true;
                BtnChangeScrbrdFolder.Visible = true;
            }
            else
            {
                label26.Visible = false;
                TxtScrBrdFolder.Visible = false;
                BtnChangeScrbrdFolder.Visible = false;
            }
        }
        private void BtnFlags_Click(object sender, EventArgs e)
        {
            frmManageFlags.ShowDialog();
        }
        private void ParticipantsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
            "This wizard will import registered pilots from the files downloaded from CIVL.\n\nBefore you start, download\n\tNation Rankings\n\tPilots Rankings\n\t" +
            "Participants File (The organiser can download this file)\n" +
            "from the CIVL website.\n" +
            "Put the files into the competition folder.\n" +
            "The wizard can import pilot data and rankings into the application.\n" +
            "We will begin with the Registered Pilots\n" +
            "Do you want to continue?", // Message text
            "Import registered pilots",           // Title of the message box
            MessageBoxButtons.YesNo,  // Buttons to display
            MessageBoxIcon.Question   // Icon type
            );

            if (result == DialogResult.Yes)
            {
                OpenFileDialog dialog = new()
                {
                    InitialDirectory = Path.GetDirectoryName(TxtDataFile.Text)

                };
                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    string? pFileName = dialog.FileName;
                    ExcelPackage? pFile;
                    ExcelWorksheet? sht1;
                    ExcelPackage? cFile;
                    ExcelWorksheet? shtp;
                    //ExcelWorksheet? shtn;

                    //add pilots
                    if (File.Exists(pFileName))
                    {
                        pFile = new ExcelPackage(pFileName);
                        cFile = new ExcelPackage(TxtDataFile.Text);
                        //get the first worksheet in the workbook
                        sht1 = pFile.Workbook.Worksheets["Worksheet"];
                        shtp = cFile.Workbook.Worksheets["Pilots"];
                        //shtn = cFile.Workbook.Worksheets["Teams"];
                        int r = 2;
                        while ((sht1?.Cells[r, Pa.FName].Value) != null)
                        {
                            shtp.Cells[r + 1, Plts.PilotID].Value = r - 1;
                            shtp.Cells[r + 1, Plts.CIVLId].Value = sht1.Cells[r, Pa.CIVLID].Value;
                            string? fName = sht1.Cells[r, Pa.FName].Value.ToString();
                            string? lName = sht1.Cells[r, Pa.LName].Value.ToString();
                            shtp.Cells[r + 1, Plts.FName].Value = fName;
                            shtp.Cells[r + 1, Plts.LName].Value = lName;
                            if (fName != null)
                            {
                                shtp.Cells[r + 1, Plts.Name].Value = fName[..1] + " " + lName;
                            }
                            shtp.Cells[r + 1, Plts.Nation].Value = sht1.Cells[r, Pa.FAINation].Value;
                            shtp.Cells[r + 1, Plts.DOB].Value = sht1.Cells[r, Pa.DOB].Value;
                            shtp.Cells[r + 1, Plts.Team].Value = sht1.Cells[r, Pa.Country].Value;
                            shtp.Cells[r + 1, Plts.NatId].Value = sht1.Cells[r, Pa.NatLic].Value;
                            shtp.Cells[r + 1, Plts.FAIId].Value = sht1.Cells[r, Pa.FAIID].Value;
                            shtp.Cells[r + 1, Plts.ParaManufact].Value = sht1.Cells[r, Pa.WingManu].Value;
                            shtp.Cells[r + 1, Plts.ParaModel].Value = sht1.Cells[r, Pa.WingMod].Value;
                            shtp.Cells[r + 1, Plts.ParaCert].Value = sht1.Cells[r, Pa.WingCert].Value;
                            if (sht1.Cells[r, Pa.Gender].Value.ToString() == "Male")
                            {
                                shtp.Cells[r + 1, Plts.Gender].Value = "M";
                            }
                            else
                            {
                                shtp.Cells[r + 1, Plts.Gender].Value = "F";
                            }
                            shtp.Cells[r + 1, Plts.DOB].Value = sht1.Cells[r, Pa.DOB].Value;
                            // Get the value from the cell
                            string? s = sht1.Cells[r, Pa.DOB].Value.ToString();
                            if (!string.IsNullOrEmpty(s) && int.TryParse(s, out int excelDateValue))
                            {
                                // Convert the numeric Excel date to a DateTime
                                DateTime baseDate = new(1900, 1, 1);
                                DateTime dateOfBirth = baseDate.AddDays(excelDateValue - 2); // Subtract 2 to account for Excel's leap year bug in 1900

                                // Calculate the age
                                int now = int.Parse(DateTime.Now.ToString("yyyyMMdd"));
                                int dob = int.Parse(dateOfBirth.ToString("yyyyMMdd"));
                                int age = (now - dob) / 10000;

                                int jlimit = Properties.Settings.Default.JuniorAge;
                                int mlimit = Properties.Settings.Default.MasterAge;

                                // Set Junior and Master flags
                                shtp.Cells[r + 1, Plts.Junior].Value = age <= jlimit ? "Y" : "N";
                                shtp.Cells[r + 1, Plts.Master].Value = age >= mlimit ? "Y" : "N";
                            }
                            else
                            {
                                // Handle invalid or empty cell value
                                shtp.Cells[r + 1, Plts.Junior].Value = "N";
                                shtp.Cells[r + 1, Plts.Master].Value = "N";
                            }



                            shtp.Cells[r + 1, Plts.TPos].Value = 1;
                            shtp.Cells[r + 1, Plts.WrpsRank].Value = GetPilotRanking(Convert.ToInt32(shtp.Cells[r + 1, Plts.CIVLId].Value));
                            shtp.Cells[r + 1, Plts.Sponsor].Value = sht1.Cells[r, Pa.Sponsor].Value;
                            //add countries
                            ////int rowCount = sht1.Dimension.Rows;
                            //List<string> countries = [];
                            //List<string> countryShrt = [];
                            //for (int row = 2; row <= rowCount; row++)
                            //{
                            //    string country = sht1.Cells[row, Pa.Country].Text;
                            //    string shrt = sht1.Cells[row, Pa.FAINation].Text;
                            //    if (!string.IsNullOrWhiteSpace(country))
                            //    {
                            //        countries.Add(country);
                            //    }
                            //    if (!string.IsNullOrWhiteSpace(shrt))
                            //    {
                            //        countryShrt.Add(shrt);
                            //    }
                            //}
                            //if (countries.Count > 0)
                            //{
                            // Remove duplicates
                            //   List<string> uniqueCountries = countries.Distinct().ToList();
                            //   List<string> ushrtCountries = countryShrt.Distinct().ToList();
                            //   for (int q = 0; q < uniqueCountries.Count; q++)
                            //    {
                            //        shtn.Cells[q + 3, 1].Value = q + 1;
                            //        shtn.Cells[q + 3, Teams.Name].Value = uniqueCountries[q];
                            //        shtn.Cells[q + 3, Teams.Nation].Value = ushrtCountries[q];
                            //        //shtn.Cells[q + 3, Teams.Rank].Value = GetNationRanking(uniqueCountries[q]);
                            //    }

                            //}
                            //add if required
                            r++;
                        }
                        cFile.Save();
                        Application.Restart();
                    }
                }


            }
        }
        private static int GetPilotRanking(int CIVLID)
        {
            string? pilotRankings = Path.GetDirectoryName(Properties.Settings.Default.WorkBook) + "\\Pilots ranking list.xlsx";
            ExcelWorksheet? shtnr;

            if (File.Exists(pilotRankings))
            {
                ExcelPackage? prExcel;
                prExcel = new ExcelPackage(pilotRankings);
                //get the first worksheet in the workbook
                shtnr = prExcel.Workbook.Worksheets["Sheet1"];

                int r = 6;
                while ((shtnr?.Cells[r, 2].Value) != null)
                {
                    //string? fname = sht1.Cells[r, 2].Value.ToString();
                    if (Convert.ToInt32(shtnr.Cells[r, 2].Value) == CIVLID)
                    {
                        return Convert.ToInt32(shtnr.Cells[r, 1].Value);
                    }
                    r++;
                }
            }
            return -1;
        }
        private void OnoffToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (OnoffToolStripMenuItem.Checked == true)
            {
                frmLanding.Show();
                frmLanding.TxtLSTitle.Text = TxtCompName.Text;
                //Load Comp Logo
                flagsDirectory = Path.Combine(appDirectory, "Flags");
                //string n = Properties.Settings.Default.CLImage;
                //string filePath = Path.Combine(flagsDirectory, "CompLogo.png");
                //Image flagImage = Image.FromFile(Properties.Settings.Default.CLImage);
                //Image thumbnail = CreateThumbnail(flagImage, 125, 128);
                //frmLanding.CL.Image = thumbnail;

                //Load Sponsor Logos
                int x = (int)Properties.Settings.Default.LCPX;
                int y = (int)Properties.Settings.Default.LCPY;
                int w = (int)Properties.Settings.Default.LCSW;
                int h = (int)Properties.Settings.Default.LCSH;
                string imageFile = Properties.Settings.Default.CLImage;
                frmLanding.LoadLogo(frmLanding.CL, w, h, x, y, imageFile);

                x = Properties.Settings.Default.PLogo1_X;
                y = Properties.Settings.Default.PLogo1_Y;
                w = Properties.Settings.Default.PLogo1_Width;
                h = Properties.Settings.Default.PLogo1_Height;
                imageFile = Properties.Settings.Default.L1Image;
                frmLanding.LoadLogo(frmLanding.PLogo1, w, h, x, y, imageFile);

                x = (int)Properties.Settings.Default.PLogo2_X;
                y = (int)Properties.Settings.Default.PLogo2_Y;
                w = (int)Properties.Settings.Default.PLogo2_Width;
                h = (int)Properties.Settings.Default.PLogo2_Height;
                frmLanding.LoadLogo(frmLanding.PLogo2, w, h, x, y, Properties.Settings.Default.L2Image);

                x = (int)Properties.Settings.Default.PLogo3_X;
                y = (int)Properties.Settings.Default.PLogo3_Y;
                w = (int)Properties.Settings.Default.PLogo3_Width;
                h = (int)Properties.Settings.Default.PLogo3_Height;
                frmLanding.LoadLogo(frmLanding.PLogo3, w, h, x, y, Properties.Settings.Default.L3Image);

                x = (int)Properties.Settings.Default.PLogo4_X;
                y = (int)Properties.Settings.Default.PLogo4_Y;
                w = (int)Properties.Settings.Default.PLogo4_Width;
                h = (int)Properties.Settings.Default.PLogo4_Height;
                frmLanding.LoadLogo(frmLanding.PLogo4, w, h, x, y, Properties.Settings.Default.L4Image);

                x = (int)Properties.Settings.Default.PLogo5_X;
                y = (int)Properties.Settings.Default.PLogo5_Y;
                w = (int)Properties.Settings.Default.PLogo5_Width;
                h = (int)Properties.Settings.Default.PLogo5_Height;
                frmLanding.LoadLogo(frmLanding.PLogo5, w, h, x, y, Properties.Settings.Default.L5Image);

                x = (int)Properties.Settings.Default.PLogo6_X;
                y = (int)Properties.Settings.Default.PLogo6_Y;
                w = (int)Properties.Settings.Default.PLogo6_Width;
                h = (int)Properties.Settings.Default.PLogo6_Height;
                frmLanding.LoadLogo(frmLanding.PLogo6, w, h, x, y, Properties.Settings.Default.L6Image);

                x = (int)Properties.Settings.Default.PLogo7_X;
                y = (int)Properties.Settings.Default.PLogo7_Y;
                w = (int)Properties.Settings.Default.PLogo7_Width;
                h = (int)Properties.Settings.Default.PLogo7_Height;
                frmLanding.LoadLogo(frmLanding.PLogo7, w, h, x, y, Properties.Settings.Default.L7Image);

                x = (int)Properties.Settings.Default.PLogo8_X;
                y = (int)Properties.Settings.Default.PLogo8_Y;
                w = (int)Properties.Settings.Default.PLogo8_Width;
                h = (int)Properties.Settings.Default.PLogo8_Height;
                frmLanding.LoadLogo(frmLanding.PLogo8, w, h, x, y, Properties.Settings.Default.L8Image);

                string backColour = Properties.Settings.Default.LandingBackColour;
                string foreColour = Properties.Settings.Default.LandingForeColour;
                frmLanding.BackColor = Color.FromName(backColour);
                frmLanding.TxtLSPilot.BackColor = Color.FromName(backColour);
                frmLanding.TxtLSScore.BackColor = Color.FromName(backColour);
                frmLanding.TxtLSTitle.BackColor = Color.FromName(backColour);
                frmLanding.TxtLSNation.BackColor = Color.FromName(backColour);
                frmLanding.Label1.BackColor = Color.FromName(backColour);
                frmLanding.Label2.BackColor = Color.FromName(backColour);
                frmLanding.Label3.BackColor = Color.FromName(backColour);

                frmLanding.TxtLSPilot.ForeColor = Color.FromName(foreColour);
                frmLanding.TxtLSScore.ForeColor = Color.FromName(foreColour);
                frmLanding.TxtLSTitle.ForeColor = Color.FromName(foreColour);
                frmLanding.TxtLSNation.ForeColor = Color.FromName(foreColour);
                frmLanding.Label1.ForeColor = Color.FromName(foreColour);
                frmLanding.Label2.ForeColor = Color.FromName(foreColour);
                frmLanding.Label3.ForeColor = Color.FromName(foreColour);
                frmLanding.PadLS.ForeColor = Color.FromName(foreColour);
            }
            else
            {
                frmLanding.Hide();
            }
        }
        private void SetupToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // Open FormLandingSetup and pass a reference to this form
            FormLandingSetup setupForm = new(frmLanding);
            setupForm.ShowDialog();
        }
        private void ManageLogosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            frmManageLogo.SpnCLSW.Value = Properties.Settings.Default.LCSW;
            frmManageLogo.SpnCLSH.Value = Properties.Settings.Default.LCSH;
            frmManageLogo.SpnL1SW.Value = Properties.Settings.Default.PLogo1_Width;
            frmManageLogo.SpnL1SH.Value = Properties.Settings.Default.PLogo1_Height;
            frmManageLogo.SpnL2SW.Value = Properties.Settings.Default.PLogo2_Width;
            frmManageLogo.SpnL2SH.Value = Properties.Settings.Default.PLogo2_Height;
            frmManageLogo.SpnL3SW.Value = Properties.Settings.Default.PLogo3_Width;
            frmManageLogo.SpnL3SH.Value = Properties.Settings.Default.PLogo3_Height;
            frmManageLogo.SpnL4SW.Value = Properties.Settings.Default.PLogo4_Width;
            frmManageLogo.SpnL4SH.Value = Properties.Settings.Default.PLogo4_Height;
            frmManageLogo.ShowDialog();
        }
        private void ViewToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (ViewToolStripMenuItem1.Checked == true)
            {
                frmJudgeDisplay.Show();
                string backColour = Properties.Settings.Default.LandingBackColour;
                string foreColour = Properties.Settings.Default.LandingForeColour;
                frmJudgeDisplay.BackColor = Color.FromName(backColour);
                frmJudgeDisplay.TxtJScore.ForeColor = Color.FromName(foreColour);
                frmJudgeDisplay.TxtJScore.BackColor = Color.FromName(backColour);
                frmJudgeDisplay.CtrlJudgePad.ForeColor = Color.FromName(foreColour);
            }
            else
            {
                frmJudgeDisplay.Hide();
            }
        }
        #region CIVL Reports
        private void MakeCIVLReports()
        {
            if (shtIndStand == null || shtCIVLO == null)
            {
                MessageBox.Show("Error: Required sheets are missing.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            List<PilotRecord> pilotRecords = [];
            int r = 3;

            // Step 1: Extract data into a list
            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                var cellValue = shtIndStand.Cells[r, IS.Name]?.Value?.ToString();
                int p = (!string.IsNullOrEmpty(cellValue)) ? FindPilotRow(cellValue) : -1;

                // Safe conversion for PilotID
                int? pilotId = null;
                if (shtIndStand.Cells[r, IS.PilotID]?.Value != null && int.TryParse(shtIndStand.Cells[r, IS.PilotID]?.Value.ToString(), out int parsedPilotID))
                {
                    pilotId = parsedPilotID;
                }

                // Safe conversion for Score
                double? score = null;
                if (shtIndStand.Cells[r, IS.Score]?.Value != null && double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value.ToString(), out double parsedScore))
                {
                    score = parsedScore;
                }

                // Extract Rounds using a loop for cleaner code
                object?[] rounds = new object?[12];
                for (int i = 0; i < rounds.Length; i++)
                {
                    rounds[i] = shtIndStand.Cells[r, IS.R1 + i]?.Value;
                }

                // Safe conversion for CIVLId
                int? civlId = null;
                if (shtPilots?.Cells[p, Plts.CIVLId]?.Value != null && int.TryParse(shtPilots.Cells[p, Plts.CIVLId]?.Value.ToString(), out int parsedCIVLId))
                {
                    civlId = parsedCIVLId;
                }

                pilotRecords.Add(new PilotRecord
                {
                    PilotID = pilotId,
                    Score = score,
                    Rounds = rounds,
                    FirstName = shtPilots?.Cells[p, Plts.FName]?.Value?.ToString(),
                    LastName = shtPilots?.Cells[p, Plts.LName]?.Value?.ToString(),
                    Nation = shtPilots?.Cells[p, Plts.Nation]?.Value?.ToString(),
                    Gender = shtPilots?.Cells[p, Plts.Gender]?.Value?.ToString(),
                    Glider = shtPilots?.Cells[p, Plts.ParaModel]?.Value?.ToString(),
                    Sponsor = shtPilots?.Cells[p, Plts.Sponsor]?.Value?.ToString(),
                    CIVLId = civlId
                });

                r++;
            }

            // Step 2: Sort by increasing Score (nulls go last)
            pilotRecords = [.. pilotRecords.OrderBy(p => p.Score ?? double.MaxValue)];

            // Step 3: Assign Ranks
            int rank = 1;
            double? prevScore = null;
            int displayedRank = 1;

            // Step 4: Write sorted data back to shtCIVLO
            r = 2; // Start writing from row 2
            foreach (var pilot in pilotRecords)
            {
                // Assign rank: If the score is the same as the previous, keep the same rank
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // Same rank as before
                }
                else
                {
                    displayedRank = rank; // New rank for different score
                }

                shtCIVLO.Cells[r, 1].Value = displayedRank; // Column A (Rank)

                shtCIVLO.Cells[r, CO.PilotID].Value = pilot.PilotID;
                shtCIVLO.Cells[r, CO.Score].Value = pilot.Score;

                for (int i = 0; i < pilot.Rounds.Length; i++)
                {
                    shtCIVLO.Cells[r, CO.R1 + i].Value = pilot.Rounds[i];
                }

                shtCIVLO.Cells[r, CO.FName].Value = pilot.FirstName;
                shtCIVLO.Cells[r, CO.LName].Value = pilot.LastName;
                shtCIVLO.Cells[r, CO.Nation].Value = pilot.Nation;
                shtCIVLO.Cells[r, CO.Gender].Value = pilot.Gender;
                shtCIVLO.Cells[r, CO.Glider].Value = pilot.Glider;
                shtCIVLO.Cells[r, CO.Sponsor].Value = pilot.Sponsor;
                shtCIVLO.Cells[r, CO.CIVLId].Value = pilot.CIVLId;

                // Update previous score and move to next rank
                prevScore = pilot.Score;
                rank++; // Always increment rank count
                r++;
            }

            SaveWorkbook();
            MessageBox.Show("CIVL Report Created with Rankings.", "CIVL Report", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // Class to store pilot data
        class PilotRecord
        {
            public int? PilotID { get; set; }
            public double? Score { get; set; }
            public object?[] Rounds { get; set; } = new object?[12];
            public string? FirstName { get; set; }
            public string? LastName { get; set; }
            public string? Nation { get; set; }
            public string? Gender { get; set; }
            public string? Glider { get; set; }
            public string? Sponsor { get; set; }
            public int? CIVLId { get; set; }
        }

        private void MakeCIVLReportToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MakeCIVLReports();
        }

        #endregion

        private void ChkCompType_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCompType.Checked)
            {
                ChkCompType.Text = "Cat1";

            }
            else
            {
                ChkCompType.Text = "Cat2";
            }
        }

        private void Setup_Click(object sender, EventArgs e)
        {

        }
        #region Texair Anemometer

        private CancellationTokenSource? aneTokenSource;
        private readonly List<byte> aneBuffer = [];
        private async void StartAnemometerPolling()
        {
            aneTokenSource = new CancellationTokenSource();

            try
            {
                while (!aneTokenSource.Token.IsCancellationRequested)
                {
                    int bytesAvailable = AnePort.BytesToRead;

                    if (bytesAvailable > 0)
                    {
                        byte[] tempBuffer = new byte[bytesAvailable];
                        AnePort.Read(tempBuffer, 0, bytesAvailable);
                        aneBuffer.AddRange(tempBuffer);

                        while (aneBuffer.Count >= 10)
                        {
                            int startIndex = aneBuffer.IndexOf(0x02);
                            if (startIndex == -1)
                            {
                                aneBuffer.Clear();
                                break;
                            }

                            if (aneBuffer.Count - startIndex < 10)
                                break;

                            if (aneBuffer[startIndex + 9] != 0x03)
                            {
                                aneBuffer.RemoveAt(startIndex); // invalid packet
                                continue;
                            }

                            // Extract speed and direction from known positions
                            string windSpeedStr = System.Text.Encoding.ASCII.GetString([.. aneBuffer.Skip(startIndex + 3).Take(3)]);
                            string windDirStr = System.Text.Encoding.ASCII.GetString([.. aneBuffer.Skip(startIndex + 6).Take(3)]);

                            aneBuffer.RemoveRange(0, startIndex + 10);

                            if (int.TryParse(windSpeedStr, out int windSpeedTenths) &&
                                int.TryParse(windDirStr, out int windDir))
                            {
                                double windSpeed = windSpeedTenths / 10.0;

                                this.Invoke(new Action(() =>
                                {
                                    TxtWSpeed.Text = windSpeed.ToString("0.0") + " m/s";
                                    TxtWDirection.Text = windDir.ToString() + "°";
                                    Compass.WindDirection = windDir;
                                    Compass.WindSpeed = windSpeed;
                                    if (ChkLogWindHistory.Checked)
                                    {
                                        WriteWindHistory(windSpeed, windDir); // 🔔 Call your logger here
                                    }
                                }));
                            }
                        }
                    }

                    await Task.Delay(1000, aneTokenSource.Token);
                }
            }
            catch (TaskCanceledException) { /* expected */ }
            catch (Exception ex)
            {
                this.Invoke(new Action(() =>
                {
                    MessageBox.Show("Polling error: " + ex.Message);
                }));
            }
        }
        private void StopAnemometerPolling()
        {
            aneTokenSource?.Cancel();
        }
        private void ChkWind_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkWind.Checked)
            {
                try
                {
                    AnePort.PortName = TxtAMDPort.Text;
                    AnePort.BaudRate = 9600;
                    AnePort.Parity = Parity.None;
                    AnePort.StopBits = StopBits.One;
                    AnePort.DataBits = 8;
                    AnePort.Handshake = Handshake.None;

                    AnePort.Open();
                    AnePort.DiscardInBuffer();
                    aneBuffer.Clear(); // Clear any leftover data
                    StartAnemometerPolling();
                }
                catch
                {
                    ChkWind.Checked = false;
                    MessageBox.Show("Anemometer Port not found. Use Device Manager to find correct port.", "AMD Port Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                StopAnemometerPolling();
                Thread.Sleep(300);
                if (AnePort.IsOpen)
                    AnePort.Close();
            }
        }



        private void TxtWPort_TextChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.WindPort = TxtWPort.Text;
            Properties.Settings.Default.Save();
        }
        private StreamWriter? windWriter;
        private CsvWriter? windCsv;
        private string? currentWindLogFile;
        private void ChkLogWindHistory_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkLogWindHistory.Checked)
            {
                StartWindLogging();
            }
            else
            {
                StopWindLogging();
            }
        }
        private void WriteWindHistory(double windSpeed, int windDir)
        {
            if (windCsv == null || windWriter == null)
                return; // Writer not ready

            // Parse max wind speed from UI
            double.TryParse(SpnMaxWindSpeed.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double maxWind);

            var record = new WindHistoryRecord
            {
                Date = DateTime.Now.ToString("dd/MM/yyyy"),
                Time = DateTime.Now.ToString("HH:mm:ss"),
                Wind = windSpeed.ToString("F1", CultureInfo.InvariantCulture),
                WindDirection = windDir.ToString(),
                OverLimit = windSpeed >= maxWind ? "1" : "0"
            };

            windCsv.WriteRecord(record);
            windCsv.NextRecord();
            // Update live wind plot (if showing)
            if (ChkPlotWind.Checked && windPlotForm.Visible)
            {
                windPlotForm.AddDataPoint(DateTime.Now, windSpeed);
            }
            // Optional flush to ensure it hits disk (you can skip for better performance)
            windWriter.Flush();

        }
        private void StartWindLogging()
        {
            string name = "WindHistory-" + DateTime.Now.ToString("yyyyMMdd") + ".CSV";
            string? dname = Path.GetDirectoryName(TxtDataFile.Text);
            if (dname == null) return;

            currentWindLogFile = Path.Combine(dname, name);
            bool fileExists = File.Exists(currentWindLogFile);
            windPlotForm?.ResumeXAxis();
            // ✅ Load existing data BEFORE opening writer
            if (windPlotForm != null && fileExists)
                LoadWindHistoryForToday(currentWindLogFile);

            // Now safe to open file for writing
            windWriter = new StreamWriter(currentWindLogFile, append: true);
            windCsv = new CsvWriter(windWriter, CultureInfo.InvariantCulture);

            if (!fileExists)
            {
                windCsv.WriteHeader<WindHistoryRecord>();
                windCsv.NextRecord();
            }
            
        }

        private void StopWindLogging()
        {
            windCsv?.Flush();
            windWriter?.Flush();

            windCsv = null;

            windWriter?.Close();
            windWriter = null;
            windPlotForm?.FreezeXAxis();
        }
        
        private void ChkPlotWind_CheckedChanged(object sender, EventArgs e)
        {

            if (ChkPlotWind.Checked)
            {
                windPlotForm.Show();
                ChkPlotWind.Text = "Plot";  // This label implies unchecking it will stop plotting
                double.TryParse(SpnMaxWindSpeed.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double maxWind);
                windPlotForm.SetMaxWindThreshold(maxWind);
            }
            else
            {
                windPlotForm.Hide();
                ChkPlotWind.Text = "Dont Plot";  // Suggests clicking it will resume plotting
            }
        }
        private void LoadWindHistoryForToday(string filePath)
        {
            if (!File.Exists(filePath))
                return;

            try
            {
                using var reader = new StreamReader(filePath);
                using var csv = new CsvReader(reader, CultureInfo.InvariantCulture);

                var records = csv.GetRecords<WindHistoryRecord>();
                foreach (var record in records)
                {
                    if (DateTime.TryParseExact(record.Date + " " + record.Time, "dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture,
                            DateTimeStyles.None, out DateTime timestamp))
                    {
                        if (timestamp.Date == DateTime.Today &&
                            double.TryParse(record.Wind, NumberStyles.Float, CultureInfo.InvariantCulture, out double speed))
                        {
                            windPlotForm?.AddDataPoint(timestamp, speed);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading wind history:\n" + ex.Message, "Load Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }


    }
    #endregion
}