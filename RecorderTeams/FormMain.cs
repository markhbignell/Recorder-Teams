using CsvHelper;
using CsvHelper.Configuration;
using Microsoft.VisualBasic;
using Microsoft.VisualBasic.Logging;
using MigraDoc;
using MigraDoc.DocumentObjectModel;
using MigraDoc.DocumentObjectModel.Shapes;
using MigraDoc.DocumentObjectModel.Tables;
using MigraDoc.Rendering;
using OfficeOpenXml;
using System.Globalization;
using System.Security.Cryptography;
using OfficeOpenXml.Style;
using OxyPlot;
using OxyPlot.Axes;
using OxyPlot.WindowsForms;
using PdfiumViewer;                 // add at top
using PdfSharp.Fonts;
using PdfSharp.Pdf;
using System;
using System.Diagnostics;
using System.Drawing;  // For Graphics, Font, Brush, Pen
using System.Drawing.Printing;
using System.Drawing.Text;

using System.IO;
using System.IO.Ports;
using System.Runtime.InteropServices;

using System.Text;
using System.Text.RegularExpressions;
using System.Timers;
using System.Windows.Forms;
using System.Xml.Linq;
using static OfficeOpenXml.ExcelErrorValue;
using static System.Runtime.InteropServices.JavaScript.JSType;
using static System.Windows.Forms.DataFormats;
using DocColor = MigraDoc.DocumentObjectModel.Color;
// Aliases for clarity
using DrawingColor = System.Drawing.Color;
using Image = System.Drawing.Image;
using Timer = System.Timers.Timer;


namespace RecorderTeams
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

        private readonly SerialPort AmdPort = new();
        private readonly SerialPort AnePort = new();
        private readonly SerialPort beaconPort = new();
        public System.Threading.Timer? timer;
        //private Timer amdTimer;
        public System.Timers.Timer? tmr;
        private AmdPoller? patpadPoller;
        private AmdPoller? texairPoller;
        //private readonly AmdManager? amdManager;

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
        private ExcelWorksheet? shtIndividualRaw;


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
        //private KnockoutSettings _settings = null!;
        private WindCircularBuffer windBuffer = null!;
        private List<WindSample>? _pendingLandingWindow;
        private DateTime? _pendingLandingTime;

        public MainForm()
        {
            InitializeComponent();
            GlobalFontSettings.FontResolver = new SimpleFontResolver();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            //_settings = SettingsManager.Load();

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

            tmr = new System.Timers.Timer
            {

                Interval = 7000,
                AutoReset = false
            };

            CompassControl2.MaxWindSpeed = (double)SpnMaxWindSpeed.Value;
            int capacity = (int)(SpnPreLanding.Value + SpnPostLanding.Value);
            windBuffer = new WindCircularBuffer(capacity);
            BtnLanded.Visible = ChkWind.Checked;
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                // Cancel any async loops (like anemometer polling)
                aneTokenSource?.Cancel();
                aneTokenSource?.Dispose();
                aneTokenSource = null;
                // Stop timers
                //amdTimer?.Change(Timeout.Infinite, Timeout.Infinite);
                //timer?.Change(Timeout.Infinite, Timeout.Infinite);

                // Close serial port safely
                package?.Dispose();
                if (AnePort.IsOpen) AnePort.Close();

                AmdPort?.Dispose();

            }
            catch (Exception ex)
            {
                // Log it or show a friendly message if needed
                MessageBox.Show($"Error during shutdown: {ex.Message}", "Shutdown Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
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

        }

        private bool AreFlyingOrderSheetsLoaded()
        {
            return shtPilots != null && shtCountry != null && shtFlyingOrder != null &&
                   shtTeamStanding != null && shtIndStand != null && shtFStanding != null &&
                   shtJStanding != null && shtMStanding != null;
        }
        private void DrawByTeamToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (AreFlyingOrderSheetsLoaded())
            {
                SetFlyingOrder();
            }
        }

        private void DrawByPilotToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (AreFlyingOrderSheetsLoaded())
            {
                SetFlyingOrderByPilot();
            }
        }

        private void DrawByWPRSToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (AreFlyingOrderSheetsLoaded())
            {
                SetFlyingOrderByWprs();
            }
        }
        private void SetFlyingOrderByWprs()
        {
            if (!FlyingOrderHelpers.ConfirmFlyingOrderRecalculation("by WPRS")) return;

            try
            {
                var pilots = FlyingOrderHelpers.LoadPilots(shtPilots!, ChkDrawByPilot.Checked);

                var orderedPilots = FlyingOrderHelpers.GenerateFlyingOrderByWprs(pilots);

                FlyingOrderHelpers.UpdateFlyingOrderSheet(orderedPilots, shtFlyingOrder!, shtPilots!);
                FlyingOrderHelpers.UpdateIndividualStandings(orderedPilots, shtIndStand!, shtIndividualRaw!, ChkDrawByPilot.Checked);
                FlyingOrderHelpers.UpdateSpecialStandings(orderedPilots, shtFStanding!, shtJStanding!, shtMStanding!);
                FlyingOrderHelpers.UpdateTeamSheet(3, shtCountry!, shtTeamStanding!);

                FinalizeFlyingOrder();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void SetFlyingOrder()
        {
            if (!FlyingOrderHelpers.ConfirmFlyingOrderRecalculation("by country")) return;

            var countries = FlyingOrderHelpers.LoadCountries(shtCountry!).OrderBy(c => c.Draw).ToList();
            var pilots = FlyingOrderHelpers.LoadPilots(shtPilots!, ChkDrawByPilot.Checked).OrderBy(p => p.Team).ThenBy(p => p.TeamPos).ToList();

            var orderedPilots = FlyingOrderHelpers.GenerateFlyingOrderByCountry(countries, pilots, (int)SpnMaxTeamSize.Value);

            // Write to the flying order sheet
            FlyingOrderHelpers.UpdateFlyingOrderSheet(orderedPilots, shtFlyingOrder!, shtPilots!);


            // Update the team standings
            FlyingOrderHelpers.UpdateTeamStanding(countries, shtTeamStanding!);

            // Update individual & special standings
            FlyingOrderHelpers.UpdateIndividualStandings(orderedPilots, shtIndStand!, shtIndividualRaw!, ChkDrawByPilot.Checked);
            FlyingOrderHelpers.UpdateSpecialStandings(orderedPilots, shtFStanding!, shtJStanding!, shtMStanding!);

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
                var allPilots = FlyingOrderHelpers.LoadPilots(shtPilots, ChkDrawByPilot.Checked);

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

                FlyingOrderHelpers.UpdateFlyingOrderSheet(pilots, shtFlyingOrder!, shtPilots!);
                FlyingOrderHelpers.UpdateIndividualStandings(pilots, shtIndStand!, shtIndividualRaw!, ChkDrawByPilot.Checked);
                FlyingOrderHelpers.UpdateSpecialStandings(pilots, shtFStanding!, shtJStanding!, shtMStanding!);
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
            SaveWorkbook();
            LoadAllData();
            _ = ToastManager.Show(this, "Flying order has been completed.", 3000, "🛫");

        }
        private void RandomiseToolStripMenuItem_Click(object sender, EventArgs e)
        {
            try
            {
                if (!ChkDrawByPilot.Checked)
                {
                    // Get Pilots sheet
                    ExcelWorksheet? wsPilots = shtPilots ?? package?.Workbook.Worksheets["Pilots"];
                    if (wsPilots == null)
                    {
                        MessageBox.Show("Pilots sheet not loaded.", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // Read count from B1
                    int count = GetCountFromB1(wsPilots, "Pilots");
                    if (count <= 0)
                    {
                        MessageBox.Show("B1 on Pilots sheet does not contain a valid count.", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // Shuffle 1..count and write to column T
                    var order = CreateShuffledOrder(count);
                    WriteOrderColumn(wsPilots, 3, order, Plts.DrawNo);
                }
                else
                {
                    // Get Teams sheet
                    ExcelWorksheet? wsTeams = shtCountry ?? package?.Workbook.Worksheets["Teams"];
                    if (wsTeams == null)
                    {
                        MessageBox.Show("Teams sheet not loaded.", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // Read count from B1
                    int count = GetCountFromB1(wsTeams, "Teams");
                    if (count <= 0)
                    {
                        MessageBox.Show("B1 on Teams sheet does not contain a valid count.", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // Shuffle 1..count and write to column D
                    var order = CreateShuffledOrder(count);
                    WriteOrderColumn(wsTeams, 3, order, Teams.Drawn);
                }

                package?.Save();
                MessageBox.Show("Draw updated.", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Randomise failed: {ex.Message}", "Randomise", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static int GetCountFromB1(ExcelWorksheet ws, string sheetLabelForError)
        {
            var b1 = ws.Cells[1, 2]?.Value?.ToString(); // B1
            if (int.TryParse(b1, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n >= 0)
                return n;

            // Some sheets store decimals/strings; try the .Text as a fallback
            var text = ws.Cells[1, 2]?.Text;
            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out n) && n >= 0)
                return n;

            throw new InvalidOperationException($"{sheetLabelForError}!B1 is not a valid integer.");
        }

        private static int[] CreateShuffledOrder(int count)
        {
            var arr = Enumerable.Range(1, count).ToArray();

            // Fisher–Yates with crypto seed
            int seed = RandomNumberGenerator.GetInt32(int.MaxValue);
            var rng = new Random(seed);

            for (int i = arr.Length - 1; i > 0; i--)
            {
                int j = rng.Next(i + 1);
                (arr[i], arr[j]) = (arr[j], arr[i]);
            }
            return arr;
        }

        private static void WriteOrderColumn(ExcelWorksheet ws, int startRow, int[] values, int targetCol)
        {
            for (int i = 0; i < values.Length; i++)
                ws.Cells[startRow + i, targetCol].Value = values[i];

            // Optional: formatting
            ws.Column(targetCol).Style.Numberformat.Format = "0";
            ws.Column(targetCol).AutoFit();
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
        #region AMD
        public enum AmdType
        {
            Texair,
            Patpad
        }

        private AmdType GetSelectedAmdType()
        {
            return RadWeck.Checked ? AmdType.Texair : AmdType.Patpad;
        }
        private async void ChkAMD_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAMD.Checked)
            {
                try
                {
                    if (AmdPort != null && !AmdPort.IsOpen)
                    {
                        AmdPort.PortName = TxtAMDPort.Text;
                        AmdPort.BaudRate = 9600;
                        AmdPort.Parity = Parity.None;
                        AmdPort.StopBits = StopBits.One;
                        AmdPort.DataBits = 8;
                        AmdPort.Handshake = Handshake.None;

                        AmdPort.Open();
                        AmdPort.DiscardInBuffer();

                        // ✅ Determine device type
                        var selectedType = GetSelectedAmdType();

                        if (selectedType == AmdType.Patpad)
                        {
                            StartPatpad(); // ✅ Call it here
                        }
                        else if (selectedType == AmdType.Texair)
                        {
                            StartTexair(); // Optional future handler
                        }
                    }
                }
                catch (Exception ex)
                {
                    ChkAMD.Checked = false;
                    MessageBox.Show($"AMD Port not found.\n{ex.Message}", "AMD Port Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                StopAmd();
                await Task.Delay(300);

                if (AmdPort?.IsOpen == true)
                    AmdPort.Close();
            }
        }

        private void StopAmd()
        {
            switch (GetSelectedAmdType())
            {
                case AmdType.Patpad:
                    StopPatpad();
                    break;

                case AmdType.Texair:
                    StopTexair();
                    break;

                default:
                    // Optionally handle unknown types
                    break;
            }
        }


        private SerialPort? GetP1()
        {
            return AmdPort;
        }


        private void ProcessTexairBuffer(byte[] buffer)
        {
            const int PacketSize = 18;
            if (buffer.Length < PacketSize)
            {
                ShowComError("Incomplete Texair packet.");
                return;
            }

            try
            {
                string dataStr = Encoding.ASCII.GetString(buffer, 1, 8);
                if (dataStr.Length < 8)
                {
                    ShowComError("Malformed Texair packet.");
                    return;
                }

                string scoreRaw = dataStr[..2];
                string windRaw = dataStr.Substring(2, 3);
                string dirRaw = dataStr.Substring(5, 3);

                string score = scoreRaw;
                if (dataStr[0] == '-')
                {
                    score = dataStr[..2];
                    SafeInvoke(() => dcPlaying = false);
                }
                else if (dataStr[0] == 'F' && dataStr.Length > 1)
                {
                    score = dataStr.Substring(1, 1);
                }

                float windSpeed = 0;
                if (float.TryParse(windRaw, out float windParsed))
                    windSpeed = windParsed / 10f;

                SafeInvoke(() =>
                {
                    txtAMD.Text = score;
                    TxtWindSpeed.Text = windSpeed.ToString("0.0");
                    TxtWindDirection.Text = dirRaw;
                });
            }
            catch (Exception ex)
            {
                ShowComError("Texair processing error: " + ex.Message);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            logWriter?.Close();
            logWriter = null;

            base.OnFormClosing(e);
        }

        private void StartPatpad()
        {
            InitPatpadLog();

            patpadPoller = new AmdPoller(AmdPort!, AmdType.Patpad, buffer =>
            {
                uint zone = BitConverter.ToUInt32(buffer, 0); // Bytes 0–3 = raw zone (0–24)
                byte score = buffer[4];                      // Byte 4 = mapped score (0–15)
                byte sensorIndex = buffer[5];                // Optional

                LogPatpadPacket(buffer, score, zone, sensorIndex);

                Invoke(() =>
                {
                    TxtScore.Text = score.ToString(); // ✅ actual score
                    frmJudgeDisplay.TxtJScore.Text = score.ToString();
                    frmJudgeDisplay.CtrlJudgePad.ClearAllShades();
                    frmJudgeDisplay.CtrlJudgePad.ShadeArea((int)zone); // ✅ shade raw zone
                });
            });

            patpadPoller.Start();
        }



        private void StopPatpad()
        {
            patpadPoller?.Stop();
        }

        private static int MapZoneToScore(byte zone)
        {
            if (zone == 0) return 0;
            if (zone >= 1 && zone <= 4) return 1;
            if (zone >= 5 && zone <= 8) return 2;
            if (zone >= 9 && zone <= 12) return 3;
            return zone - 9 + 4; // zones 13–24 → scores 4–15
        }

        private StreamWriter? logWriter;

        private void InitPatpadLog()
        {
            if (logWriter != null) return;

            string? dname = Path.GetDirectoryName(TxtDataFile.Text);
            if (string.IsNullOrWhiteSpace(dname)) return;

            string logFile = Path.Combine(dname, $"patpad_log_{DateTime.Now:yyyyMMdd_HHmmss}.txt");

            logWriter = new StreamWriter(logFile, append: false)
            {
                AutoFlush = true
            };

            Debug.WriteLine($"Patpad log written to: {logFile}");
        }

        private void LogPatpadPacket(byte[] buffer, byte score, uint zone, byte sensorIndex)
        {
            string timestamp = DateTime.Now.ToString("HH:mm:ss");
            string raw = BitConverter.ToString(buffer).Replace("-", " ");
            string logLine = $"{timestamp} | Score: {score} | Zone: {zone} | Sensor: {sensorIndex} | Raw: {raw}";
            logWriter?.WriteLine(logLine);
        }
        private void ShowComError(string message)
        {
            SafeInvoke(() =>
            {
                MessageBox.Show(message, "COM Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                ChkAMD.Checked = false;
            });
        }
        private void StartTexair()
        {
            texairPoller = new AmdPoller(AmdPort!, AmdType.Texair, buffer =>
            {
                // Ensure we only process complete packets
                if (buffer.Length >= 18)
                {
                    ProcessTexairBuffer(buffer);
                }
            });

            texairPoller.Start();
        }
        private void StopTexair()
        {
            texairPoller?.Stop();
            texairPoller = null;
        }
        #endregion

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

                if (!string.IsNullOrEmpty(nation) && flagFiles.TryGetValue(nation, out string? flagPath))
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
                frmStanding.DgStanding["Female", gridRow].Value = shtIndStand.Cells[r, ISFormat.Gender].Value?.ToString() ?? "";
                frmStanding.DgStanding["Junior", gridRow].Value = shtIndStand.Cells[r, ISFormat.Junior].Value?.ToString() ?? "";

                if (shtIndStand.Cells[r, IS.Score].Value != null)
                    frmStanding.DgStanding["Score", gridRow].Value = shtIndStand.Cells[r, IS.Score].Value;

                // Load R1 to R12 with a loop
                foreach (var (colIndex, round) in IS.Rounds.Select((col, i) => (col, i + 1)))
                {
                    var value = shtIndStand.Cells[r, colIndex].Value;

                    if (value != null)
                    {
                        frmStanding.DgStanding[$"R{round}", gridRow].Value = value.ToString();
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

                graphics.Clear(System.Drawing.Color.Transparent); // Optional: fill background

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
            //ExcelPackage.LicenseContext = new NonCommercialLicenseContext();
            ExcelPackage.License.SetNonCommercialPersonal("Mark Bignell");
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
            shtIndividualRaw = GetSheet("IndividualRaw");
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

            DataFileGenerator.CreateWorkbookStructure(filePath, this);

            Application.Restart();
        }
        #region AMD


        #endregion
        private void PNum_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
        {
            if (e.KeyCode != Keys.Enter)
                return;

            if (string.IsNullOrWhiteSpace(txtPilotNumber.Text))
                return;

            if (!int.TryParse(txtPilotNumber.Text, out int targetPilot))
            {
                MessageBox.Show("Invalid pilot number!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtPilotNumber.Clear();
                return;
            }

            if (targetPilot > lastPilotNumber)
            {
                MessageBox.Show("Pilot number too high!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtPilotNumber.Clear();
                return;
            }

            if (!TryGetPilotRow(targetPilot, out _))
            {
                MessageBox.Show("Pilot number not found!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtPilotNumber.Clear();
                return;
            }


            int round = Convert.ToInt32(theRound.Value);

            if (!HasPilotFlownInRaw(targetPilot, round))
            {
                if (shtFlyingOrder != null)
                    GetPilot(shtF: shtFlyingOrder);
                TxtScore.Focus();
            }
            else
            {
                MessageBox.Show("Pilot has already flown this round!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtPilotNumber.Clear();
            }
            // New check: ensure pilot is in the flying order
            if (!IsPilotInFlyingOrder(targetPilot))
            {
                MessageBox.Show("Pilot is not in the flying order for this round!", "Knockout Elimination", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtPilotNumber.Clear();
                txtPilotNumber.Focus();
                return;
            }
        }
        private bool IsPilotInFlyingOrder(int pilotID)
        {
            if (shtFlyingOrder == null)
                return false;

            for (int r = 3; shtFlyingOrder.Cells[r, FO.PilotID]?.Value != null; r++)
            {
                if (int.TryParse(shtFlyingOrder.Cells[r, FO.PilotID]?.Value.ToString(), out int id) && id == pilotID)
                {
                    return true;
                }
            }

            return false;
        }
        private bool HasPilotFlownInRaw(int pilotID, int round)
        {
            if (shtIndividualRaw == null)
                return false;

            int row = FindPilotRowInSheet(pilotID, shtIndividualRaw);
            if (row <= 0)
                return false;

            var scoreValue = shtIndividualRaw.Cells[row, IS.Score + round]?.Value?.ToString()?.Trim();
            return !string.IsNullOrWhiteSpace(scoreValue);
        }

        private bool TryGetPilotRow(int pilotNumber, out int rowNumber)
        {
            for (int i = 0; i < frmStanding.DgStanding.RowCount; i++)
            {
                var cell = frmStanding.DgStanding[1, i].Value;
                if (cell != null && int.TryParse(cell.ToString(), out int cellValue) && cellValue == pilotNumber)
                {
                    rowNumber = i;
                    return true;
                }
            }

            rowNumber = -1;
            return false;
        }
        private bool IsPilotDNQ(int rowNumber)
        {
            int roundColumn = 7 + Convert.ToInt32(theRound.Value);
            var cellValue = frmStanding.DgStanding[roundColumn, rowNumber]?.Value?.ToString()?.Trim().ToUpperInvariant();

            return cellValue == "DNQ";
        }
        private bool HasPilotFlown(int rowNumber)
        {
            int roundColumn = 7 + Convert.ToInt32(theRound.Value);
            var cell = frmStanding.DgStanding[roundColumn, rowNumber].Value;
            return cell != null;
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

        void TxtScore_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
        {
            if (e.KeyCode != Keys.Enter)
                return;

            if (TxtScore.Text.Length < 1)
            {
                TxtScore.Clear();
                return;
            }

            // If not a reflight, clear judge/landing pad highlights and process the AMD code
            if (!chkReFlight.Checked)
            {
                frmLanding.PadLS.ClearAllShades();
                frmJudgeDisplay.CtrlJudgePad.ClearAllShades();
                ProcessAMDCode(Convert.ToInt32(TxtScore.Text));
                UpdateScore();
                if (!string.IsNullOrEmpty(txtCountry.Text)
                    && !txtCountry.Text.StartsWith("Indiv"))
                {
                    UpdateTeamScore();
                }
                UpdateCategoryScore(chkFemale.Checked, frmFStanding.dgFStanding, shtFStanding!, [4, 7], "Female");
                UpdateCategoryScore(chkJunior.Checked, frmJStanding.dgJStanding, shtJStanding!, [4, 7], "Junior");
                UpdateCategoryScore(ChkMaster.Checked, frmMStanding.dgMStanding, shtMStanding!, [4, 7], "Master");

                if (shtFlyingOrder != null)
                    UpdateLandingScore(shtF: shtFlyingOrder);
            }
            AutoRankAllStandings();
            // Always write to ScoreHistory (handles reflight + status/note/wind etc.)
            UpdateScoreDatabase();
            SavePendingWindSnapshotCsv();
            // --- Safe save + scoreboard copy ---
            if (ChkScoreBoard.Checked)
            {
                try
                {
                    lock (_saveGate)
                    {
                        SaveWorkbook();

                        UpdateScoreboardFile();

                        string tfileName = Path.Combine(TxtScrBrdFolder.Text, Path.GetFileName(TxtDataFile.Text));
                        File.Copy(TxtDataFile.Text, tfileName, true);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Unable to update scoreboard file:\n{ex.Message}",
                                    "Scoreboard Copy", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }

            // Reset UI for next entry
            TxtScore.Clear();
            txtPilotNumber.Clear();
            //txtName.Clear();
            txtCountry.Clear();
            chkFemale.Checked = false;
            chkJunior.Checked = false;
            ChkMaster.Checked = false;
            chkReFlight.Checked = false;
            txtNote.Clear();
            comboStatus.Text = "Normal";
            txtPilotNumber.Focus();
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
            if (count <= 0)
                return;

            for (int i = 0; i < count; i++)
            {
                int area = start + i;

                frmLanding?.PadLS?.ShadeArea(area);
                frmJudgeDisplay?.CtrlJudgePad?.ShadeArea(area);
            }
        }

        private void UpdateLandingScore(ExcelWorksheet shtF)
        {
            if (!int.TryParse(txtPilotNumber.Text, out int inputPilotId))
                return;

            frmLanding.TxtLSPilot.Text = txtPilotName.Text;
            frmLanding.TxtLSNation.Text = txtCountry.Text;
            frmLanding.TxtLSScore.Text = TxtScore.Text;
            frmJudgeDisplay.TxtJScore.Text = TxtScore.Text;

            int r = 3;
            int maxRows = shtF.Dimension?.End.Row ?? 1000; // fallback in case Dimension is null
            bool pilotFound = false;

            while (r <= maxRows && shtF.Cells[r, FO.PilotID].Value != null)
            {
                if (int.TryParse(shtF.Cells[r, FO.PilotID].Value?.ToString(), out int pilotId) &&
                    pilotId == inputPilotId)
                {
                    pilotFound = true;
                    break;
                }
                r++;
            }

            if (!pilotFound)
                return;

            string? nation = shtF.Cells[r, FO.Nation].Value?.ToString();
            if (!string.IsNullOrWhiteSpace(nation))
            {
                foreach (string filePath in Directory.GetFiles(flagsDirectory, "*.png"))
                {
                    string flagName = Path.GetFileNameWithoutExtension(filePath);
                    if (string.Equals(flagName, nation, StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            using Image flagImage = Image.FromFile(filePath);
                            Image thumbnail = CreateThumbnail(flagImage, 325, 180);
                            frmLanding.PicLSFlag.Image = thumbnail;
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"Failed to load flag for {nation}: {ex.Message}", "Flag Image Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                        break;
                    }
                }
            }
        }
        #region Update score
        private const int ROUND_SCORE_START_COLUMN = 8;
        private const int ROUND_INPUT_COLUMN_OFFSET = 7;
        private const int MAX_ROUNDS = 12;
        private const int EXCEL_START_ROW = 3;
        private const int MAX_EXCEL_ROWS = 1000;

        private void UpdateScore()
        {
            int pilotID = Convert.ToInt32(txtPilotNumber.Text);
            int round = Convert.ToInt32(theRound.Value);
            int newScore = Convert.ToInt32(TxtScore.Text);
            //string pilotIdStr = pilotID.ToString();

            int formRow = FindPilotRowInForm(pilotID);
            frmStanding.DgStanding[ROUND_INPUT_COLUMN_OFFSET + round, formRow].Value = newScore;

            // --- Only update individual standings if qualified ---
            if (IsPilotIndividuallyQualified(pilotID, round))
            {
                int[] scores = GetRoundScores(formRow);
                int totalScore = CalculateTotalScore(scores, round);
                UpdateFormScores(formRow, totalScore);

                int sheetRow = FindPilotRowInSheet(pilotID, shtIndStand!);
                if (sheetRow > 0)
                {
                    shtIndStand!.Cells[sheetRow, IS.Score + round].Value = newScore;
                    shtIndStand.Cells[sheetRow, IS.Score].Value = totalScore;
                }
            }

            // --- Always update IndividualRaw ---
            int rawRow = FindPilotRowInSheet(pilotID, shtIndividualRaw!);
            if (rawRow > 0)
            {
                shtIndividualRaw!.Cells[rawRow, IS.Score + round].Value = newScore;
            }

            SaveWorkbook();
        }

        private bool IsPilotIndividuallyQualified(int pilotID, int round)
        {
            if (shtIndStand == null)
                return false;

            int row = FindPilotRowInSheet(pilotID, shtIndStand);
            if (row <= 0)
                return false;

            var cellValue = shtIndStand.Cells[row, IS.Score + round]?.Value?.ToString()?.Trim();
            return !string.Equals(cellValue, "DNQ", StringComparison.OrdinalIgnoreCase);
        }
        //private bool IsCategoryQualified(int pilotID, int round, ExcelWorksheet sheet, IStandingFormat format)
        //{
        //    if (sheet == null) return false;

        // int row = FindPilotRowInSheet(pilotID, sheet, format.PilotID);
        //    if (row <= 0)
        //        return false;

        //    var cellValue = sheet.Cells[row, format.Score + round]?.Value?.ToString()?.Trim();
        //    return !string.Equals(cellValue, "DNQ", StringComparison.OrdinalIgnoreCase);
        // }

        /*        private int GetCutoffForRound(int round)
                {
                    if (round <= 6) return int.MaxValue;
                    if (round <= 8) return _settings.CutoffR7R8;
                    if (round <= 10) return _settings.CutoffR9R10;
                    return _settings.CutoffR11R12;
                }
                private static void WriteScoreToSheet(ExcelWorksheet sheet, int pilotID, int round, int score)
                {
                    int row = FindPilotRowInSheet(pilotID, sheet);
                    if (row > 0)
                    {
                        sheet.Cells[row, IS.Score + round].Value = score;
                    }
                }
                private bool IsPilotQualified(int pilotID, int round)
                {
                    if (shtIndStand == null || shtIndividualRaw == null)
                        return false;

                    int row = FindPilotRowInSheet(pilotID, shtIndStand);
                    if (row <= 0)
                        return false;

                    // 1. Is the pilot DNQ?
                    var cellValue = shtIndStand.Cells[row, IS.Score + round]?.Value?.ToString()?.Trim();
                    bool isDNQ = string.Equals(cellValue, "DNQ", StringComparison.OrdinalIgnoreCase);

                    if (isDNQ)
                    {
                        // 2. If DNQ, check if pilot has flown (in IndividualRaw)
                        int rawRow = FindPilotRowInSheet(pilotID, shtIndividualRaw);
                        var rawScore = shtIndividualRaw.Cells[rawRow, IS.Score + round]?.Value?.ToString()?.Trim();
                        bool hasFlown = !string.IsNullOrWhiteSpace(rawScore);

                        if (hasFlown)
                            return true; // ✅ allow DNQ pilot who has flown

                        // 3. Check if pilot is in flying order (team-qualified)
                        return IsPilotInOrderSheet(pilotID);
                    }

                    // 4. Not DNQ — always allowed
                    return true;
                }

                private bool IsPilotInOrderSheet(int pilotID)
                {
                    for (int r = 3; shtFlyingOrder?.Cells[r, FO.PilotID]?.Value != null; r++)
                    {
                        if (int.TryParse(shtFlyingOrder.Cells[r, FO.PilotID]?.ToString(), out int id) && id == pilotID)
                            return true;
                    }
                    return false;
                }
        */
        private static int FindPilotRowInSheet(int pilotID, ExcelWorksheet sheet)
        {
            int row = EXCEL_START_ROW;
            while (sheet?.Cells[row, IS.PilotID]?.Value != null)
            {
                if (int.TryParse(sheet.Cells[row, IS.PilotID].Value?.ToString(), out int id) && id == pilotID)
                    return row;

                row++;
                if (row > MAX_EXCEL_ROWS)
                    break;
            }
            return -1;
        }
        private int FindPilotRowInForm(int pilotID)
        {
            int row = 0;
            while (row < frmStanding.DgStanding.Rows.Count)
            {
                if (Convert.ToInt32(frmStanding.DgStanding[1, row].Value) == pilotID)
                    return row;
                row++;
            }
            MessageBox.Show("Pilot not found in the form standings.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            throw new Exception("Pilot not found in form.");
        }

        private int[] GetRoundScores(int row)
        {
            int[] scores = new int[MAX_ROUNDS];
            for (int i = 0; i < scores.Length; i++)
            {
                var cellValue = frmStanding.DgStanding[ROUND_SCORE_START_COLUMN + i, row].Value;
                scores[i] = (cellValue != null && int.TryParse(cellValue.ToString(), out int score)) ? score : 0;
            }
            return scores;
        }


        private static int CalculateTotalScore(int[] scores, int round)
        {
            return (round >= 5) ? scores.Sum() - scores.Max() : scores.Sum();
        }

        private void UpdateFormScores(int row, int totalScore)
        {
            frmStanding.DgStanding["Score", row].Value = totalScore;
            frmStanding.DgStanding.Refresh();
        }

        private int FindPilotRowInSheet(int pilotID)
        {
            int row = EXCEL_START_ROW;
            while (shtIndStand?.Cells[row, IS.Name].Value != null)
            {
                if (Convert.ToInt32(shtIndStand.Cells[row, IS.PilotID].Value) == pilotID)
                    return row;

                row++;
                if (row > MAX_EXCEL_ROWS)
                {
                    MessageBox.Show("Pilot not found in the Excel standings sheet.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    throw new Exception("Pilot not found in sheet.");
                }
            }

            MessageBox.Show("Pilot not found in the Excel standings sheet.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            throw new Exception("Pilot not found in sheet.");
        }

        private void UpdateSheetScores(int row, int round, int newScore, int totalScore)
        {
            if (shtIndStand == null)
            {
                MessageBox.Show("Excel sheet not loaded.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                throw new InvalidOperationException("Sheet is not initialized.");
            }

            shtIndStand.Cells[row, IS.Score + round].Value = newScore;
            shtIndStand.Cells[row, IS.Score].Value = totalScore;
            SaveWorkbook();
        }



        private static readonly Lock _saveGate = new();

        public void SaveWorkbook()
        {
            if (string.IsNullOrWhiteSpace(TxtDataFile.Text))
            {
                MessageBox.Show("No file path set.", "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Serialize all write operations to the workbook in-process
            lock (_saveGate)
            {
                const int maxAttempts = 5;
                for (int attempt = 1; attempt <= maxAttempts; attempt++)
                {
                    try
                    {
                        package?.Save();
                        return; // success
                    }
                    catch (IOException) when (attempt < maxAttempts)
                    {
                        // brief backoff for transient locks (e.g., another thread just touched the file)
                        System.Threading.Thread.Sleep(120);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Failed to save workbook:\n{ex.Message}", "Save Error",
                                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }

                MessageBox.Show("Failed to save workbook due to a sharing violation.",
                                "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void AutoRankAllStandings()
        {
            try
            {
                if (shtIndStand == null || shtTeamStanding == null) return;

                int currentRound = (int)theRound.Value;





                // Save and reload the workbook to refresh views
                SaveWorkbook();
                LoadAllData();

                _ = ToastManager.Show(this, "✅ Standings automatically re-ranked", 1500, "🏁");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating standings automatically:\n{ex.Message}",
                                "Ranking Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static bool IsFileLocked(string filePath)
        {
            try
            {
                using FileStream stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                return false;
            }
            catch (IOException)
            {
                return true;
            }
        }

        #endregion
        #region Scoredatabase
        private void UpdateScoreDatabase()
        {
            package?.Workbook.Calculate();

            if (shtScoreHistory == null)
                return;

            if (!int.TryParse(shtScoreHistory.Cells[1, 2].Value?.ToString(), out int baseRow))
                baseRow = 0;

            int row = baseRow + 3;

            WriteDateTime(row);
            WritePilotInfo(row);
            WriteScoreInfo(row);
            WriteWindData(row);
            WriteReFlightStatus(row);
            WriteStatusAndNote(row);
            WriteLandingWindWindow(row);

            SaveWorkbook();
        }
        private void WriteDateTime(int row)
        {
            shtScoreHistory!.Cells[row, 1].Value = DateTime.Today.ToShortDateString(); // Date
            shtScoreHistory!.Cells[row, 2].Value = DateTime.Now.ToString("T");         // Time
        }

        private void WritePilotInfo(int row)
        {
            if (int.TryParse(txtPilotNumber.Text, out int pilotNum))
                shtScoreHistory!.Cells[row, 3].Value = pilotNum; // Pilot Number

            shtScoreHistory!.Cells[row, 4].Value = txtPilotName.Text;  // Name
            shtScoreHistory!.Cells[row, 5].Value = txtCountry.Text;    // Country
            shtScoreHistory!.Cells[row, 6].Value = theRound.Value;     // Round
        }

        private void WriteScoreInfo(int row)
        {
            if (int.TryParse(TxtScore.Text, out int score))
                shtScoreHistory!.Cells[row, 7].Value = score;
        }

        private void WriteWindData(int row)
        {
            if (ChkAMD.Checked || ChkWind.Checked)
            {
                if (float.TryParse(TxtWindSpeed.Text, out float windSpeed))
                    shtScoreHistory!.Cells[row, 8].Value = windSpeed;

                if (int.TryParse(TxtWindDirection.Text, out int windDir))
                    shtScoreHistory!.Cells[row, 9].Value = windDir;
            }
        }

        private void WriteReFlightStatus(int row)
        {
            if (chkReFlight.Checked)
                shtScoreHistory!.Cells[row, 10].Value = "Re-Flight";
        }

        private void WriteStatusAndNote(int row)
        {
            shtScoreHistory!.Cells[row, 11].Value = comboStatus.Text; // Status
            shtScoreHistory!.Cells[row, 12].Value = txtNote.Text;      // Note
        }
        private void WriteLandingWindWindow(int row)
        {
            // Col 13 (M) – Average landing wind
            if (double.TryParse(TxtAvgLandingWind.Text,
                                NumberStyles.Float,
                                CultureInfo.InvariantCulture,
                                out double avg))
            {
                shtScoreHistory!.Cells[row, 13].Value = avg;
            }

            // Col 14 (N) – Max landing wind
            if (double.TryParse(TxtMaxLanding.Text,
                                NumberStyles.Float,
                                CultureInfo.InvariantCulture,
                                out double max))
            {
                shtScoreHistory!.Cells[row, 14].Value = max;
            }

            // Col 15 (O) – Min landing wind
            if (double.TryParse(TxtMinLanding.Text,
                                NumberStyles.Float,
                                CultureInfo.InvariantCulture,
                                out double min))
            {
                shtScoreHistory!.Cells[row, 15].Value = min;
            }
        }

        #endregion

        #region Scoreboard
        private void UpdateScoreboardFile()
        {
            string filePath = GetScoreboardFilePath();
            if (string.IsNullOrWhiteSpace(filePath))
                return;

            try
            {
                if (File.Exists(filePath))
                    File.Delete(filePath);

                var records = new List<ScoreRecord> { CreateScoreRecord() };

                using var writer = new StreamWriter(filePath);
                using var csv = new CsvWriter(writer, CultureInfo.InvariantCulture);
                csv.WriteRecords(records);

                // Optional: confirm success
                // MessageBox.Show("Scoreboard updated successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to write scoreboard file.\n\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string GetScoreboardFilePath()
        {
            string folderPath = TxtScrBrdFolder.Text;

            if (string.IsNullOrWhiteSpace(folderPath))
            {
                MessageBox.Show("Scoreboard folder path is empty.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return string.Empty;
            }

            if (!Directory.Exists(folderPath))
            {
                MessageBox.Show("Scoreboard folder does not exist.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return string.Empty;
            }

            return Path.Combine(folderPath, "Score.txt");
        }

        private ScoreRecord CreateScoreRecord()
        {
            string scoreValue = chkReFlight.Checked ? "Reflight" : TxtScore.Text;

            return new ScoreRecord
            {
                Round = theRound.Value.ToString(),
                PilotNum = txtPilotNumber.Text,
                Pilot = txtPilotName.Text,
                Country = txtCountry.Text,
                Score = scoreValue
            };
        }
        #endregion
        #region Update Score
        private void UpdateCategoryScore(
    bool isChecked,
    DataGridView categoryGrid,
    dynamic categorySheet,
    int[] columnOffsets, // [categoryGridOffset, mainGridOffset]
    string categoryName)
        {
            if (!isChecked) return;

            int pilotID = Convert.ToInt32(txtPilotNumber.Text);
            int round = Convert.ToInt32(theRound.Value);
            int score = Convert.ToInt32(TxtScore.Text);

            // --- Find pilot in category grid ---
            int catRow = 0;
            while (Convert.ToInt32(categoryGrid[1, catRow].Value) != pilotID)
            {
                catRow++;
                if (catRow >= categoryGrid.Rows.Count)
                    throw new Exception($"{categoryName} standing: pilot not found.");
            }

            // --- Find pilot in main grid ---
            int mainRow = 0;
            while (Convert.ToInt32(frmStanding.DgStanding[1, mainRow].Value) != pilotID)
            {
                mainRow++;
                if (mainRow >= frmStanding.DgStanding.Rows.Count)
                    throw new Exception("Main standing: pilot not found.");
            }

            // --- Copy round scores from main to category grid ---
            for (int i = 0; i < 12; i++)
            {
                categoryGrid[columnOffsets[0] + i, catRow].Value =
                    frmStanding.DgStanding[columnOffsets[1] + i, mainRow].Value;
            }

            // --- Find and optionally update Excel sheet if not DNQ ---
            int sheetRow = 3;
            while (categorySheet?.Cells[sheetRow, FS.PilotID].Value != null)
            {
                if (Convert.ToInt32(categorySheet.Cells[sheetRow, FS.PilotID].Value) == pilotID)
                {
                    var scoreCell = categorySheet.Cells[sheetRow, FS.Score + round]?.Value?.ToString()?.Trim();
                    bool isDNQ = string.Equals(scoreCell, "DNQ", StringComparison.OrdinalIgnoreCase);

                    if (!isDNQ)
                    {
                        categorySheet.Cells[sheetRow, FS.Score + round].Value = score;
                        categorySheet.Cells[sheetRow, FS.Score].Value = frmStanding.DgStanding["Score", mainRow].Value;
                        SaveWorkbook();
                    }
                    else
                    {
                        // Optional: log or notify skip
                        Debug.WriteLine($"Skipped writing score for DNQ pilot {pilotID} in {categoryName} category.");
                    }

                    break;
                }

                sheetRow++;
                if (sheetRow > 1000)
                    throw new Exception($"{categoryName} Excel sheet: pilot not found.");
            }
        }


        private void UpdateTeamScore()
        {
            if (shtIndStand == null || shtFStanding == null || shtJStanding == null ||
                shtTeamStanding == null || shtFlyingOrder == null || shtPilots == null ||
                shtCountry == null || theRound == null)
            {
                MessageBox.Show("Required data sheets or controls are not loaded.");
                return;
            }

            try
            {
                int round = Convert.ToInt32(theRound.Value);
                string fullTeamName = txtCountry.Text.Trim();
                if (string.IsNullOrWhiteSpace(fullTeamName))
                    return;



                // ✅ Proceed for qualified team
                int calculatedScore = CalculateTeamScore();
                int dgPos = UpdateTeamStanding(calculatedScore);
                UpdateSpreadsheet(calculatedScore, dgPos);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private int FindTeamRowInSheet(string teamName)
        {
            for (int r = 3; shtTeamStanding?.Cells[r, TS.Team]?.Value != null; r++)
            {
                if (GetCellText(shtTeamStanding, r, TS.Team)
                    .Equals(teamName, StringComparison.OrdinalIgnoreCase))
                {
                    return r;
                }
            }
            return -1;
        }

        private int CalculateTeamScore()
        {
            if (shtPilots == null)
                return 0;

            int round = Convert.ToInt32(theRound.Value);
            string teamName = txtCountry.Text.Trim();
            int maxTeamSize = (int)SpnMaxTeamSize.Value;
            int numToScore = (int)SpnNumToScore.Value;

            List<int> scores = [];

            for (int r = 3; shtPilots.Cells[r, Plts.PilotID].Value != null; r++)
            {
                string team = shtPilots.Cells[r, Plts.Team].Value?.ToString()?.Trim() ?? "";

                if (!team.Equals(teamName, StringComparison.OrdinalIgnoreCase))
                    continue;

                int teamPos = int.TryParse(
                    shtPilots.Cells[r, Plts.TPos].Value?.ToString(),
                    out int tp) ? tp : 0;

                // NEW RULE
                if (teamPos < 1 || teamPos > maxTeamSize)
                    continue;

                int pilotId = Convert.ToInt32(shtPilots.Cells[r, Plts.PilotID].Value);

                int score = GetPilotRoundScore(pilotId, round);

                if (score >= 0)
                    scores.Add(score);
            }

            scores.Sort();
            return scores.Take(Math.Min(numToScore, scores.Count)).Sum();
        }
        private int GetPilotRoundScore(int pilotId, int round)
        {
            for (int i = 0; i < frmStanding.DgStanding.RowCount; i++)
            {
                if (int.TryParse(frmStanding.DgStanding["PilotNum", i]?.Value?.ToString(), out int id)
                    && id == pilotId)
                {
                    if (int.TryParse(frmStanding.DgStanding[7 + round, i]?.Value?.ToString(), out int score))
                        return score;
                }
            }

            return -1;
        }

        private int UpdateTeamStanding(int calculatedScore)
        {
            const int SCORE_START_COLUMN = 3;
            const int ROUND_COLUMN_OFFSET = 2;
            const int MAX_ROUNDS = 12;

            int round = Convert.ToInt32(theRound.Value);
            int totalScore = 0;
            int gridRow = -1;

            string fullTeamName = txtCountry.Text.Trim();
            //string? fullTeamName = GetFullTeamNameFromAbbreviation(abbrev);
            if (string.IsNullOrWhiteSpace(fullTeamName))
                return -1;

            for (int i = 0; i < frmTStanding.dgTeamStanding.RowCount; i++)
            {
                if (frmTStanding.dgTeamStanding["Country", i]?.Value?.ToString() == fullTeamName)
                {
                    frmTStanding.dgTeamStanding[ROUND_COLUMN_OFFSET + round, i].Value = calculatedScore;

                    for (int j = 0; j < MAX_ROUNDS; j++)
                    {
                        var cellVal = frmTStanding.dgTeamStanding[SCORE_START_COLUMN + j, i]?.Value;
                        if (cellVal != null && int.TryParse(cellVal.ToString(), out int parsed))
                        {
                            totalScore += parsed;
                        }
                    }

                    frmTStanding.dgTeamStanding["Score", i].Value = totalScore;
                    frmTStanding.dgTeamStanding.Refresh();
                    gridRow = i;
                    break;
                }
            }

            return gridRow;
        }


        private static string GetCellText(ExcelWorksheet sheet, int row, int col) =>
            sheet?.Cells[row, col]?.Value?.ToString()?.Trim() ?? "";

        private void UpdateSpreadsheet(int calculatedScore, int dgPos)
        {
            if (dgPos < 0)
                return; // Country not found in team standings grid

            int round = Convert.ToInt32(theRound.Value);
            int row = 3;

            string fullTeamName = txtCountry.Text.Trim();
            //string? fullTeamName = GetFullTeamNameFromAbbreviation(abbrev);
            if (string.IsNullOrWhiteSpace(fullTeamName))
                return;

            while (shtTeamStanding?.Cells[row, TS.Team]?.Value?.ToString() != null)
            {
                if (shtTeamStanding.Cells[row, TS.Team]?.Value?.ToString() == fullTeamName)
                {
                    shtTeamStanding.Cells[row, TS.Score + round].Value = calculatedScore;

                    var totalScoreVal = frmTStanding.dgTeamStanding["Score", dgPos].Value;
                    shtTeamStanding.Cells[row, TS.Score].Value = totalScoreVal;

                    SaveWorkbook();
                    break;
                }

                row++;
                if (row > 1000) // sanity cap
                    break;
            }
        }


        #endregion
        private void TxtScore_KeyPress(object sender, KeyPressEventArgs e)
        {
            const char Backspace = (char)Keys.Back;

            // Allow only digits and backspace
            bool isDigit = char.IsDigit(e.KeyChar);
            bool isBackspace = e.KeyChar == Backspace;

            e.Handled = !(isDigit || isBackspace);
        }

        #region Settings
        private void LoadSettings()
        {
            try
            {
                // --- File and competition info ---
                TxtDataFile.Text = Properties.Settings.Default.WorkBook;
                TxtCompName.Text = Properties.Settings.Default.CompName;
                TxtAMDPort.Text = Properties.Settings.Default.AMDPort;
                TxtWPort.Text = Properties.Settings.Default.WindPort;
                TxtScrBrdFolder.Text = Properties.Settings.Default.ScrBrdFolder;

                // --- Scoring & rounds ---
                SpnMaxTeamSize.Value = Properties.Settings.Default.MaxTeamSize;
                SpnNumToScore.Value = Properties.Settings.Default.ScoringTeamSize;
                SpnMaxScore.Value = Properties.Settings.Default.MaxScore;
                SpnRoundsCompleted.Value = Properties.Settings.Default.RoundsDone;
                SpnFirstPilotNumber.Value = Properties.Settings.Default.FirstPilot;
                theRound.Value = Properties.Settings.Default.CurrentRound;
                SpnLastTeamRnd.Value = Properties.Settings.Default.LastTeamRound;
                SpnCut1.Value = Properties.Settings.Default.Cut1;
                SpnCut2.Value = Properties.Settings.Default.Cut2;
                SpnCut3.Value = Properties.Settings.Default.Cut3;
                SpnFirstKORnd.Value = Properties.Settings.Default.FirstKORnd;
                ChkKnockout.Checked = Properties.Settings.Default.KOenable;
                BtnApplyKnockout.Visible = Properties.Settings.Default.KOenable;


                SpnPreLanding.Value = Properties.Settings.Default.PreLandingTime;
                SpnPostLanding.Value = Properties.Settings.Default.PostLandingTime;

                // --- Weather & hardware settings ---
                SpnMaxWindSpeed.Value = Properties.Settings.Default.MaxWindSpeed;


                // --- Pilot categories ---
                SpnJuniorAge.Value = Properties.Settings.Default.JuniorAge;
                SpnMasterAge.Value = Properties.Settings.Default.MasterAge;
                ChkDrawByPilot.Checked = Properties.Settings.Default.DrawByPilot;
                ChkCompType.Checked = Properties.Settings.Default.CompCat;

                // --- Pad Type radio buttons ---
                RadPat.Checked = Properties.Settings.Default.PadType;
                RadWeck.Checked = !Properties.Settings.Default.PadType;

                // --- Logo settings ---
                LoadLogoSettings();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading settings: {ex.Message}", "Settings Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadLogoSettings()
        {
            var logoForm = frmManageLogo;

            logoForm.SpnCLSW.Value = Properties.Settings.Default.LCSW;
            logoForm.SpnCLSH.Value = Properties.Settings.Default.LCSH;

            for (int i = 1; i <= 8; i++)
            {
                if (logoForm.Controls[$"SpnL{i}SW"] is NumericUpDown widthControl)
                {
                    if (Properties.Settings.Default[$"PLogo{i}_Width"] is decimal widthVal)
                        widthControl.Value = ClampValue(widthVal, widthControl.Minimum, widthControl.Maximum);
                }

                if (logoForm.Controls[$"SpnL{i}SH"] is NumericUpDown heightControl)
                {
                    if (Properties.Settings.Default[$"PLogo{i}_Height"] is decimal heightVal)
                        heightControl.Value = ClampValue(heightVal, heightControl.Minimum, heightControl.Maximum);
                }
            }
        }

        private static decimal ClampValue(decimal value, decimal min, decimal max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }


        private void RadPat_CheckedChanged(object sender, EventArgs e)
        {
            if (!RadPat.Focused)
                return; // Avoid unintended updates during programmatic changes

            Properties.Settings.Default.PadType = RadPat.Checked;
            Properties.Settings.Default.Save();
        }
        private void ChkDrawByPilot_CheckedChanged(object sender, EventArgs e)
        {
            bool isByPilot = ChkDrawByPilot.Checked;

            Properties.Settings.Default.DrawByPilot = isByPilot;
            Properties.Settings.Default.Save();

            ChkDrawByPilot.Text = isByPilot ? "Draw by Team" : "Draw by Pilot";
        }
        private void ChkCompType_CheckedChanged(object sender, EventArgs e)
        {

            bool isCat1 = ChkCompType.Checked;

            Properties.Settings.Default.CompCat = isCat1;
            Properties.Settings.Default.Save();

            ChkCompType.Text = isCat1 ? "Cat1" : "Cat2";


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
            if (e.RowIndex < 0 || shtCountry == null || package == null)
                return;

            try
            {
                if (Application.OpenForms.OfType<FrmCountryDetails>().Any())
                    return;

                var selectedRow = dataGridCountry.Rows[e.RowIndex];

                string countryName = selectedRow.Cells[0]?.Value?.ToString() ?? string.Empty;
                string shortName = selectedRow.Cells[1]?.Value?.ToString() ?? string.Empty;
                decimal teamSize = ConvertToDecimalSafe(selectedRow.Cells[2]?.Value);
                decimal drawn = ConvertToDecimalSafe(selectedRow.Cells[3]?.Value);

                using FrmCountryDetails form = new(package, shtCountry)
                {
                    Mode = CountryEditMode.Edit
                };

                form.TxtName.Text = countryName;
                form.TxtSName.Text = shortName;
                form.SpnTeamSize.Value = teamSize;
                form.SpnDrawn.Value = drawn;

                form.ShowDialog();
                LoadCountries();

                _ = ToastManager.Show(this, "Country updated", 2000, "🌍");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while opening country details:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }



        private static decimal ConvertToDecimalSafe(object? value)
        {
            return decimal.TryParse(value?.ToString(), out decimal result) ? result : 0;
        }
        private void IndividualStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (individualStandingToolStripMenuItem.Checked)
                frmStanding.Show();
            else
                frmStanding.Hide();
        }
        private void FemaleStandingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (femaleStandingToolStripMenuItem.Checked)
                frmFStanding.Show();
            else
                frmFStanding.Hide();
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
                MessageBox.Show(
                    "Remember to go back to Score to update system.",
                    "Hint",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );

                TxtScore.Focus();
            }
        }
        private void ChkReFlight_CheckStateChanged(object sender, EventArgs e)
        {
            TxtScore.Focus();
        }
        private void ComboStatus_TextChanged(object sender, EventArgs e)
        {
            TxtScore.Focus();
        }
        private void BtnAddCountry_Click(object sender, EventArgs e)
        {
            if (shtCountry == null || package == null)
                return;

            // Count countries safely (optional if unused)
            shtCountry.Cells["B1"].Formula = "COUNTA(A3:A100)";
            package.Workbook.Calculate();

            if (!int.TryParse(shtCountry.Cells["B1"].Value?.ToString(), out int _))
            {
                MessageBox.Show("Could not determine number of existing countries.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using FrmCountryDetails frmCountryDetails = new(package, shtCountry)
            {
                Mode = CountryEditMode.Add // ✅ enum-based mode selection
            };

            if (frmCountryDetails.ShowDialog() == DialogResult.OK)
            {
                SaveWorkbook();
                LoadCountries();
                //_ = ToastManager.Show(this, "✅ New country added", 2500);
            }
        }



        private void BtnDeleteCountry_Click(object sender, EventArgs e)
        {
            if (dataGridCountry.CurrentCell == null || shtCountry == null)
            {
                ShowError("No country selected or the country sheet is unavailable.");
                return;
            }

            int rowIndex = dataGridCountry.CurrentCell.RowIndex;
            string? countryName = dataGridCountry.Rows[rowIndex].Cells[1]?.Value?.ToString();

            if (string.IsNullOrWhiteSpace(countryName))
            {
                ShowError("Invalid country selected.");
                return;
            }

            var confirm = MessageBox.Show(
                $"Are you sure you want to delete the country: {countryName}?",
                "Delete Country",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes)
                return;

            try
            {
                int sheetRow = FindCountryRow(countryName);

                if (sheetRow > 0)
                {
                    shtCountry.DeleteRow(sheetRow);
                    SaveWorkbook();
                    LoadCountries();

                    _ = ToastManager.Show(this, $"🗑️ Country '{countryName}' deleted", 2500);
                }
                else
                {
                    ShowError($"Country '{countryName}' not found in the sheet.");
                }
            }
            catch (Exception ex)
            {
                ShowError($"An error occurred while deleting the country:\n{ex.Message}");
            }


        }
        private static void ShowError(string message)
        {
            MessageBox.Show(message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        private static void ShowInfo(string message)
        {
            MessageBox.Show(message, "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        private int FindCountryRow(string countryName)
        {
            if (shtCountry == null)
                throw new InvalidOperationException("Country sheet is not initialized.");

            if (string.IsNullOrWhiteSpace(countryName))
                throw new ArgumentException("Country name cannot be null or empty.", nameof(countryName));

            const int startRow = 3; // Assuming headers are in rows 1-2
            const int nameColumn = 2; // "B" column (index 2)
            const int maxRows = 1000; // Safety limit to avoid infinite loops

            for (int row = startRow; row < maxRows; row++)
            {
                var cellValue = shtCountry.Cells[row, nameColumn]?.Value;
                if (cellValue == null)
                    break; // Reached the end of the data

                if (string.Equals(cellValue.ToString(), countryName, StringComparison.OrdinalIgnoreCase))
                    return row;
            }

            return -1; // Not found
        }

        private void BtnAddPilot_Click(object sender, EventArgs e)
        {
            if (shtPilots == null || shtCountry == null || package == null)
            {
                MessageBox.Show("Required data sources (Pilot sheet, Country sheet, or package) are not initialized.",
                                "Missing Resources", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using FrmPilotDetails frmPilotDetails = new(package, shtPilots, shtCountry)
            {
                add = true
            };

            frmPilotDetails.ShowDialog();


            LoadAllData();

        }

        private void BtnDeletePilot_Click(object sender, EventArgs e)
        {
            if (dataGridPilots.CurrentCell == null || shtPilots == null)
            {
                ShowError("No pilot selected or the pilots sheet is unavailable.");
                return;
            }

            int rowIndex = dataGridPilots.CurrentCell.RowIndex;
            string? pilotIdStr = dataGridPilots.Rows[rowIndex].Cells[0]?.Value?.ToString(); // Adjust column index

            if (string.IsNullOrWhiteSpace(pilotIdStr))
            {
                ShowError("Invalid pilot selection.");
                return;
            }

            DialogResult confirm = MessageBox.Show(
                $"Are you sure you want to delete the pilot with ID: {pilotIdStr}?",
                "Delete Pilot",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes)
                return;

            try
            {
                int sheetRow = FindPilotRowByID(pilotIdStr);

                if (sheetRow > 0)
                {
                    shtPilots.DeleteRow(sheetRow);
                    SaveWorkbook();
                    LoadPilots();
                    ShowInfo($"Pilot ID '{pilotIdStr}' deleted successfully.");
                }
                else
                {
                    ShowError($"Pilot ID '{pilotIdStr}' not found in the sheet.");
                }
            }
            catch (Exception ex)
            {
                ShowError($"An error occurred while deleting the pilot:\n{ex.Message}");
            }
        }


        private int FindPilotRowByID(string pilotId)
        {
            if (shtPilots == null)
                throw new InvalidOperationException("Pilots sheet is not initialized.");

            if (string.IsNullOrWhiteSpace(pilotId))
                throw new ArgumentException("Pilot ID cannot be null or empty.", nameof(pilotId));

            const int startRow = 3;
            const int maxRows = 1000;

            for (int row = startRow; row <= maxRows; row++)
            {
                var cellValue = shtPilots.Cells[row, Plts.PilotID]?.Value;
                if (cellValue == null)
                    break;

                string sheetPilotId = cellValue.ToString() ?? string.Empty;

                if (string.Equals(sheetPilotId, pilotId, StringComparison.OrdinalIgnoreCase))
                    return row;
            }

            return -1;
        }


        private void BtnAddJudge_Click(object sender, EventArgs e)
        {
            BtnAddJudge_Click(package);
        }

        private void BtnAddJudge_Click(ExcelPackage? package)
        {
            if (package == null || shtJudges == null)
            {
                MessageBox.Show("Judges sheet or workbook not initialized.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Optional: safer count without formula
            int rowCount = CountNonEmptyRows(startRow: 3, column: 1); // Column A

            using FrmJudgeDetails frmJudgeDetails = new(wb: package, judgeSheet: shtJudges)
            {
                add = true
            };

            if (frmJudgeDetails.ShowDialog() == DialogResult.OK)
            {
                int newRow = rowCount + 3;

                shtJudges.Cells[newRow, Jdgs.Name].Value = frmJudgeDetails.TxtJudgeName.Text;
                shtJudges.Cells[newRow, Jdgs.Role].Value = frmJudgeDetails.ComboRole.Text;

                if (int.TryParse(frmJudgeDetails.TxtCIVL.Text, out int civlId))
                    shtJudges.Cells[newRow, Jdgs.CivlId].Value = civlId;
                else
                    shtJudges.Cells[newRow, Jdgs.CivlId].Value = 999999; // fallback

                SaveWorkbook();
                LoadJudges();
            }
        }

        private int CountNonEmptyRows(int startRow, int column, int maxRows = 100)
        {
            int count = 0;
            for (int i = startRow; i < startRow + maxRows; i++)
            {
                if (shtJudges!.Cells[i, column]?.Value != null)
                    count++;
                else
                    break;
            }
            return count;
        }


        private void BtnDeleteJudge_Click(object sender, EventArgs e)
        {
            if (DataGridJudges.CurrentCell == null || shtJudges == null)
            {
                ShowError("No judge selected or the judges sheet is unavailable.");
                return;
            }

            int rowIndex = DataGridJudges.CurrentCell.RowIndex;
            string? judgeName = DataGridJudges.Rows[rowIndex].Cells[0]?.Value?.ToString();

            if (string.IsNullOrWhiteSpace(judgeName))
            {
                ShowError("Invalid judge selected.");
                return;
            }

            DialogResult confirm = MessageBox.Show(
                $"Are you sure you want to delete the judge: {judgeName}?",
                "Delete Judge",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirm != DialogResult.Yes)
                return;

            try
            {
                int sheetRow = FindJudgeRow(judgeName);

                if (sheetRow > 0)
                {
                    shtJudges.DeleteRow(sheetRow);
                    SaveWorkbook();
                    LoadJudges();
                    ShowInfo($"Judge '{judgeName}' deleted successfully.");
                }
                else
                {
                    ShowError($"Judge '{judgeName}' not found in the sheet.");
                }
            }
            catch (Exception ex)
            {
                ShowError($"An error occurred while deleting the judge:\n{ex.Message}");
            }

            void ShowError(string message) =>
                MessageBox.Show(message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);

            void ShowInfo(string message) =>
                MessageBox.Show(message, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private int FindJudgeRow(string judgeName)
        {
            if (shtJudges == null)
                throw new InvalidOperationException("Judges sheet is not initialized.");

            if (string.IsNullOrWhiteSpace(judgeName))
                throw new ArgumentException("Judge name cannot be null or empty.", nameof(judgeName));

            const int startRow = 3; // Assuming headers occupy rows 1–2
            const int maxRows = 1000; // Safety cap

            for (int row = startRow; row <= maxRows; row++)
            {
                var cellValue = shtJudges.Cells[row, Jdgs.Name]?.Value;
                if (cellValue == null)
                    break; // End of data

                string sheetJudgeName = cellValue.ToString() ?? string.Empty;

                if (string.Equals(sheetJudgeName, judgeName, StringComparison.OrdinalIgnoreCase))
                    return row;
            }

            return -1; // Not found
        }
        private void CheckToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MakeADataFile();
        }
        private void DataGridJudges_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (package == null || shtJudges == null)
            {
                MessageBox.Show("Judges data is not available.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (e.RowIndex < 0 || e.RowIndex >= DataGridJudges.Rows.Count)
            {
                MessageBox.Show("Invalid judge selection.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var selectedRow = DataGridJudges.Rows[e.RowIndex];

                using FrmJudgeDetails frmJudgeDetails = new(wb: package, judgeSheet: shtJudges)
                {
                    add = false
                };

                frmJudgeDetails.ComboRole.Items.Clear(); // Optional: if you're repopulating it manually
                frmJudgeDetails.TxtJudgeName.Text = selectedRow.Cells[0]?.Value?.ToString() ?? string.Empty;
                frmJudgeDetails.ComboRole.Text = selectedRow.Cells[1]?.Value?.ToString() ?? string.Empty;
                frmJudgeDetails.TxtCIVL.Text = selectedRow.Cells[2]?.Value?.ToString() ?? string.Empty;

                var result = frmJudgeDetails.ShowDialog();

                // Optional: reload only if changes were made
                if (result == DialogResult.OK)
                {
                    SaveWorkbook();
                    LoadJudges();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"An error occurred while opening judge details:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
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

        private void SpnMaxWindSpeed_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.MaxWindSpeed = (int)SpnMaxWindSpeed.Value;
            Properties.Settings.Default.Save();
            CompassControl2.MaxWindSpeed = (int)SpnMaxWindSpeed.Value;
        }
        private void SpnPreLanding_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PreLandingTime = (int)SpnPreLanding.Value;
            Properties.Settings.Default.Save();
            ResizeWindBuffer();

        }
        private void SpnPostLanding_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.PostLandingTime = (int)SpnPostLanding.Value;
            Properties.Settings.Default.Save();
            ResizeWindBuffer();
        }
        private void ResizeWindBuffer()
        {
            if (windBuffer == null)
                return;

            int preSeconds = (int)SpnPreLanding.Value;
            int postSeconds = (int)SpnPostLanding.Value;

            int capacity = preSeconds + postSeconds;

            windBuffer.SetCapacity(capacity);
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

            if (shtTeamStanding == null || shtCountry == null)
            {
                MessageBox.Show("Required sheets are not available.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // Check if round is already marked as cleaned
            if (shtTeamStanding.Cells[1, 3 + currentRound]?.Value?.ToString() == "C")
            {
                MessageBox.Show("This round has already been cleaned!", "Round Cleaned", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Confirm round cleanup
            DialogResult confirm = MessageBox.Show(
                "Are you sure you want to end the round? The team scores will be edited.",
                "End of Round Cleanup",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
                return;

            // Loop through countries
            for (int row = 3; shtCountry.Cells[row, Teams.Name]?.Value != null; row++)
            {
                int teamSize = Convert.ToInt32(shtCountry.Cells[row, Teams.TSize]?.Value ?? 0);
                string? teamName = shtCountry.Cells[row, Teams.Name]?.Value?.ToString();

                if (teamSize < minTeamSize && !string.IsNullOrEmpty(teamName) && !teamName.StartsWith("Indiv"))
                {
                    int teamRow = FindTeamRow(teamName);

                    if (teamRow > 0)
                    {
                        int missingPilots = minTeamSize - teamSize;
                        int additionalScore = missingPilots * maxScore;

                        AddMaxScoresToTeam(teamRow, additionalScore, currentRound);
                    }
                }
            }

            // ✅ Mark the round as cleaned
            shtTeamStanding.Cells[1, 3 + currentRound].Value = "C";

            // ✅ Save and refresh
            SpnRoundsCompleted.Value = currentRound;
            SaveWorkbook();
            LoadTeamStanding();

            // ✅ Optional Toast for UX
            _ = ToastManager.Show(this, $"Round {currentRound} ended and scores updated.", 3000, "🏁");
        }


        private int FindTeamRow(string teamName)
        {
            if (shtTeamStanding == null || string.IsNullOrWhiteSpace(teamName))
                return -1;

            const int startRow = 3;
            const int maxRows = 1000; // Prevents infinite loop on malformed sheets

            for (int row = startRow; row <= maxRows; row++)
            {
                var cellValue = shtTeamStanding.Cells[row, TS.Team]?.Value;
                if (cellValue == null)
                    break;

                string sheetTeamName = cellValue.ToString() ?? string.Empty;

                if (string.Equals(sheetTeamName, teamName, StringComparison.OrdinalIgnoreCase))
                    return row;
            }

            return -1;
        }

        private void AddMaxScoresToTeam(int teamRow, int additionalScore, int currentRound)
        {
            if (shtTeamStanding == null)
                throw new InvalidOperationException("The team standings sheet is not initialized.");

            const int roundColumnOffset = 3;
            int roundColumn = roundColumnOffset + currentRound;

            try
            {
                // Update total score
                var totalCell = shtTeamStanding.Cells[teamRow, TS.Score];
                int currentTotal = Convert.ToInt32(totalCell?.Value ?? 0);
                totalCell!.Value = currentTotal + additionalScore;

                // Update round-specific score
                var roundCell = shtTeamStanding.Cells[teamRow, roundColumn];
                int currentRoundScore = Convert.ToInt32(roundCell?.Value ?? 0);
                roundCell!.Value = currentRoundScore + additionalScore;
            }
            catch (FormatException ex)
            {
                throw new InvalidCastException("One or more score cells contain non-numeric data.", ex);
            }
            catch (Exception ex)
            {
                throw new Exception($"Error updating scores for team at row {teamRow}.", ex);
            }
        }

        private void TxtAMD_TextChanged(object sender, EventArgs e)
        {
            string text = txtAMD.Text.Trim();

            if (string.IsNullOrEmpty(text) || text.StartsWith('-'))
                return;

            if (int.TryParse(text, out int value) && value == 0)
            {
                if (tmr != null)
                    tmr.Enabled = true;
            }
        }

        private void TheRound_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.CurrentRound = (int)theRound.Value;
            Properties.Settings.Default.Save();

        }
        private void BtnChangeScrbrdFolder_Click(object sender, EventArgs e)
        {
            using FolderBrowserDialog dlg = new()
            {
                Description = "Select a folder"
            };

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                TxtScrBrdFolder.Text = dlg.SelectedPath;

                Properties.Settings.Default.ScrBrdFolder = dlg.SelectedPath;
                Properties.Settings.Default.Save();
            }
        }

        private void TxtDataFile_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            ChangeFolder();
        }

        private void BtnChangeDatafile_Click(object sender, EventArgs e)
        {
            ChangeFolder();
        }

        private void ChangeFolder()
        {
            using OpenFileDialog dialog = new()
            {
                Title = "Select Workbook File",
                Filter = "Excel Files|*.xlsx;*.xlsm;*.xls|All Files|*.*",
                InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
            };

            if (dialog.ShowDialog() == DialogResult.OK)
            {
                TxtDataFile.Text = dialog.FileName;
                Properties.Settings.Default.WorkBook = dialog.FileName;
                Properties.Settings.Default.Save();

                MessageBox.Show(
                    "To apply changes to the workbook, the application will now restart.",
                    "Workbook Changed",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                Application.Restart();
            }
        }

        private void ChkScoreBoard_CheckedChanged(object sender, EventArgs e)
        {
            bool isVisible = ChkScoreBoard.Checked;

            label26.Visible = isVisible;
            TxtScrBrdFolder.Visible = isVisible;
            BtnChangeScrbrdFolder.Visible = isVisible;
        }

        private void BtnFlags_Click(object sender, EventArgs e)
        {
            if (frmManageFlags != null)
            {
                frmManageFlags.ShowDialog();
            }
            else
            {
                MessageBox.Show("Flag management form is not initialized.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private async void ParticipantsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
                "This wizard will import registered pilots from CIVL data.\n\nBefore starting, download the following files:\n" +
                " - Nation Rankings\n - Pilots Rankings\n - Participants File\n\nPut them in the competition folder.\n\n" +
                "We’ll start with the Registered Pilots file. Do you want to continue?",
                "Import Registered Pilots",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (result != DialogResult.Yes)
                return;

            using OpenFileDialog dialog = new()
            {
                InitialDirectory = Path.GetDirectoryName(TxtDataFile.Text),
                Filter = "Excel Files|*.xlsx;*.xlsm|All Files|*.*"
            };

            if (dialog.ShowDialog() != DialogResult.OK)
                return;

            try
            {
                using var pFile = new ExcelPackage(dialog.FileName);
                using var cFile = new ExcelPackage(TxtDataFile.Text);

                var sourceSheet = pFile.Workbook.Worksheets["Worksheet"];
                var targetSheet = cFile.Workbook.Worksheets["Pilots"];
                var teamSheet = cFile.Workbook.Worksheets["Teams"];

                if (sourceSheet == null || targetSheet == null)
                    throw new Exception("One or both required worksheets are missing.");

                ImportPilotsFromWorksheet(sourceSheet, targetSheet);
                cFile.Save();
                PopulateTeamsFromPilots(targetSheet, teamSheet);
                cFile.Save();

                // Optional: show toast and restart
                _ = ToastManager.Show(this, "Pilot data imported! Restarting...", 3500, "✅");
                await Task.Delay(3500);
                Application.Restart();
            }
            catch (Exception ex)
            {
                _ = ToastManager.Show(this, "❌ Import failed: " + ex.Message, 4000);
                // Optional fallback for long messages:
                MessageBox.Show($"Import failed:\n{ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static void ImportPilotsFromWorksheet(ExcelWorksheet source, ExcelWorksheet target)
        {
            int r = 2;
            while (source.Cells[r, Pa.FName]?.Value != null)
            {
                ImportPilotRow(source, target, r);
                r++;
            }
        }
        private static void ImportPilotRow(ExcelWorksheet src, ExcelWorksheet tgt, int row)
        {
            int targetRow = row + 1;

            tgt.Cells[targetRow, Plts.PilotID].Value = row - 1;
            tgt.Cells[targetRow, Plts.CIVLId].Value = src.Cells[row, Pa.CIVLID].Value;

            string? fName = src.Cells[row, Pa.FName].Text;
            string? lName = src.Cells[row, Pa.LName].Text;
            tgt.Cells[targetRow, Plts.FName].Value = fName;
            tgt.Cells[targetRow, Plts.LName].Value = lName;
            tgt.Cells[targetRow, Plts.Name].Value = !string.IsNullOrEmpty(fName) ? fName + " " + lName : "";

            tgt.Cells[targetRow, Plts.Nation].Value = src.Cells[row, Pa.FAINation].Value;
            tgt.Cells[targetRow, Plts.DOB].Value = src.Cells[row, Pa.DOB].Value;
            tgt.Cells[targetRow, Plts.Team].Value = src.Cells[row, Pa.Country].Value;
            tgt.Cells[targetRow, Plts.NatId].Value = src.Cells[row, Pa.NatLic].Value;
            tgt.Cells[targetRow, Plts.FAIId].Value = src.Cells[row, Pa.FAIID].Value;
            tgt.Cells[targetRow, Plts.WrpsRank].Value = src.Cells[row, Pa.Ranking].Value;
            tgt.Cells[targetRow, Plts.ParaManufact].Value = src.Cells[row, Pa.WingManu].Value;
            tgt.Cells[targetRow, Plts.ParaModel].Value = src.Cells[row, Pa.WingMod].Value;
            tgt.Cells[targetRow, Plts.ParaCert].Value = src.Cells[row, Pa.WingCert].Value;
            tgt.Cells[targetRow, Plts.Gender].Value = src.Cells[row, Pa.Gender].Text == "Male" ? "M" : "F";

            CalculatePilotAgeAndCategories(src.Cells[row, Pa.DOB].Value?.ToString(), tgt, targetRow);

            tgt.Cells[targetRow, Plts.TPos].Value = 1;
            //tgt.Cells[targetRow, Plts.WrpsRank].Value = GetPilotRanking(Convert.ToInt32(tgt.Cells[targetRow, Plts.CIVLId].Value));
            tgt.Cells[targetRow, Plts.Sponsor].Value = src.Cells[row, Pa.Sponsor].Value;
        }
        private static void CalculatePilotAgeAndCategories(string? excelDateValue, ExcelWorksheet sheet, int row)
        {
            if (string.IsNullOrWhiteSpace(excelDateValue))
            {
                sheet.Cells[row, Plts.Junior].Value = "N";
                sheet.Cells[row, Plts.Master].Value = "N";
                return;
            }

            if (!DateTime.TryParseExact(
                    excelDateValue,
                    "dd/MM/yyyy HH:mm:ss",
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out DateTime dob))
            {
                sheet.Cells[row, Plts.Junior].Value = "N";
                sheet.Cells[row, Plts.Master].Value = "N";
                return;
            }

            int age = DateTime.Today.Year - dob.Year;
            if (dob.Date > DateTime.Today.AddYears(-age))
                age--;

            sheet.Cells[row, Plts.Junior].Value =
                age <= Properties.Settings.Default.JuniorAge ? "Y" : "N";

            sheet.Cells[row, Plts.Master].Value =
                age >= Properties.Settings.Default.MasterAge ? "Y" : "N";
        }


        private void PopulateTeamsFromPilots(ExcelWorksheet source, ExcelWorksheet tgt)
        {

            var teamData = new Dictionary<(string TeamName, string Nation), int>();

            int row = 3;
            while (source.Cells[row, Plts.Name].Value != null)
            {
                string team = source.Cells[row, Plts.Team]?.Text?.Trim() ?? "";
                string nation = source.Cells[row, Plts.Nation]?.Text?.Trim() ?? "";

                if (!string.IsNullOrEmpty(team) && !string.IsNullOrEmpty(nation))
                {
                    var key = (team, nation);
                    if (!teamData.ContainsKey(key))
                        teamData[key] = 0;

                    teamData[key]++;
                }

                row++;
            }

            // Clear previous data in Teams sheet
            int startRow = 3;
            for (int i = 0; i < 100; i++)
            {
                for (int col = 1; col <= 5; col++) // Assuming max 5 columns
                    shtCountry!.Cells[startRow + i, col].Value = null;
            }

            // Write team data
            int teamRow = 3;
            foreach (var entry in teamData)
            {
                tgt.Cells[teamRow, Teams.Name].Value = entry.Key.TeamName;
                tgt.Cells[teamRow, Teams.Nation].Value = entry.Key.Nation;
                tgt.Cells[teamRow, Teams.TSize].Value = entry.Value;
                tgt.Cells[teamRow, Teams.Drawn].Value = 0; // Default to 0, can be updated later

                teamRow++;
            }
        }


        private void OnoffToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (OnoffToolStripMenuItem.Checked)
            {
                frmLanding.Show();
                frmLanding.TxtLSTitle.Text = TxtCompName.Text;

                // Load Comp Logo
                flagsDirectory = Path.Combine(appDirectory, "Flags");

                int x = (int)Properties.Settings.Default.LCPX;
                int y = (int)Properties.Settings.Default.LCPY;
                int w = (int)Properties.Settings.Default.LCSW;
                int h = (int)Properties.Settings.Default.LCSH;
                string imageFile = Properties.Settings.Default.CLImage;
                frmLanding.LoadLogo(frmLanding.CL, w, h, x, y, imageFile);

                // Sponsor Logos 1 to 8
                x = Properties.Settings.Default.PLogo1_X;
                y = Properties.Settings.Default.PLogo1_Y;
                w = Properties.Settings.Default.PLogo1_Width;
                h = Properties.Settings.Default.PLogo1_Height;
                imageFile = Properties.Settings.Default.L1Image;
                frmLanding.LoadLogo(frmLanding.PLogo1, w, h, x, y, imageFile);

                x = Properties.Settings.Default.PLogo2_X;
                y = Properties.Settings.Default.PLogo2_Y;
                w = Properties.Settings.Default.PLogo2_Width;
                h = Properties.Settings.Default.PLogo2_Height;
                frmLanding.LoadLogo(frmLanding.PLogo2, w, h, x, y, Properties.Settings.Default.L2Image);

                x = Properties.Settings.Default.PLogo3_X;
                y = Properties.Settings.Default.PLogo3_Y;
                w = Properties.Settings.Default.PLogo3_Width;
                h = Properties.Settings.Default.PLogo3_Height;
                frmLanding.LoadLogo(frmLanding.PLogo3, w, h, x, y, Properties.Settings.Default.L3Image);

                x = Properties.Settings.Default.PLogo4_X;
                y = Properties.Settings.Default.PLogo4_Y;
                w = Properties.Settings.Default.PLogo4_Width;
                h = Properties.Settings.Default.PLogo4_Height;
                frmLanding.LoadLogo(frmLanding.PLogo4, w, h, x, y, Properties.Settings.Default.L4Image);

                x = Properties.Settings.Default.PLogo5_X;
                y = Properties.Settings.Default.PLogo5_Y;
                w = Properties.Settings.Default.PLogo5_Width;
                h = Properties.Settings.Default.PLogo5_Height;
                frmLanding.LoadLogo(frmLanding.PLogo5, w, h, x, y, Properties.Settings.Default.L5Image);

                x = Properties.Settings.Default.PLogo6_X;
                w = Properties.Settings.Default.PLogo6_Width;
                h = Properties.Settings.Default.PLogo6_Height;
                frmLanding.LoadLogo(frmLanding.PLogo6, w, h, x, y, Properties.Settings.Default.L6Image);

                x = Properties.Settings.Default.PLogo7_X;
                y = Properties.Settings.Default.PLogo7_Y;
                w = Properties.Settings.Default.PLogo7_Width;
                h = Properties.Settings.Default.PLogo7_Height;
                frmLanding.LoadLogo(frmLanding.PLogo7, w, h, x, y, Properties.Settings.Default.L7Image);

                x = Properties.Settings.Default.PLogo8_X;
                y = Properties.Settings.Default.PLogo8_Y;
                w = Properties.Settings.Default.PLogo8_Width;
                h = Properties.Settings.Default.PLogo8_Height;
                frmLanding.LoadLogo(frmLanding.PLogo8, w, h, x, y, Properties.Settings.Default.L8Image);

                // Apply colors
                string backColour = Properties.Settings.Default.LandingBackColour;
                string foreColour = Properties.Settings.Default.LandingForeColour;
                System.Drawing.Color backColor = System.Drawing.Color.FromName(backColour);
                System.Drawing.Color foreColor = System.Drawing.Color.FromName(foreColour);

                frmLanding.BackColor = backColor;
                frmLanding.TxtLSTitle.BackColor = backColor;
                frmLanding.TxtLSPilot.BackColor = backColor;
                frmLanding.TxtLSScore.BackColor = backColor;
                frmLanding.TxtLSNation.BackColor = backColor;
                frmLanding.Label1.BackColor = backColor;
                frmLanding.Label2.BackColor = backColor;
                frmLanding.Label3.BackColor = backColor;

                frmLanding.TxtLSTitle.ForeColor = foreColor;
                frmLanding.TxtLSPilot.ForeColor = foreColor;
                frmLanding.TxtLSScore.ForeColor = foreColor;
                frmLanding.TxtLSNation.ForeColor = foreColor;
                frmLanding.Label1.ForeColor = foreColor;
                frmLanding.Label2.ForeColor = foreColor;
                frmLanding.Label3.ForeColor = foreColor;
                frmLanding.PadLS.ForeColor = foreColor;

                // ✅ Toast: Landing screen enabled
                _ = ToastManager.Show(this, "Landing screen enabled", 3000, "🖥️");
            }
            else
            {
                frmLanding.Hide();

                // ✅ Toast: Landing screen hidden
                _ = ToastManager.Show(this, "Landing screen hidden", 3000, "🙈");
            }
        }

        private void SetupToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (frmLanding == null || frmLanding.IsDisposed)
            {
                MessageBox.Show("Landing screen is not available.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using FormLandingSetup setupForm = new(frmLanding);
            setupForm.ShowDialog();
        }

        private void ManageLogosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // Competition Logo
            frmManageLogo.SpnCLSW.Value = Properties.Settings.Default.LCSW;
            frmManageLogo.SpnCLSH.Value = Properties.Settings.Default.LCSH;

            // Sponsor Logos (SpnL1SW - SpnL4SH, extendable)
            for (int i = 1; i <= 4; i++)
            {
                var widthSetting = (int?)Properties.Settings.Default[$"PLogo{i}_Width"];
                var heightSetting = (int?)Properties.Settings.Default[$"PLogo{i}_Height"];

                if (frmManageLogo.Controls.Find($"SpnL{i}SW", true).FirstOrDefault() is NumericUpDown widthControl && widthSetting.HasValue)
                    widthControl.Value = widthSetting.Value;

                if (frmManageLogo.Controls.Find($"SpnL{i}SH", true).FirstOrDefault() is NumericUpDown heightControl && heightSetting.HasValue)
                    heightControl.Value = heightSetting.Value;
            }

            frmManageLogo.ShowDialog();
        }

        private void ViewToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (ViewToolStripMenuItem1.Checked == true)
            {
                frmJudgeDisplay.Show();
                string backColour = Properties.Settings.Default.LandingBackColour;
                string foreColour = Properties.Settings.Default.LandingForeColour;
                frmJudgeDisplay.BackColor = System.Drawing.Color.FromName(backColour);
                frmJudgeDisplay.TxtJScore.ForeColor = System.Drawing.Color.FromName(foreColour);
                frmJudgeDisplay.TxtJScore.BackColor = System.Drawing.Color.FromName(backColour);
                frmJudgeDisplay.CtrlJudgePad.ForeColor = System.Drawing.Color.FromName(foreColour);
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

            COFormat CO = new();
            List<PilotRecord> pilotRecords = [];
            int r = 3;

            // Step 1: Extract pilot data from IndividualStanding
            while (shtIndStand.Cells[r, IS.PilotID]?.Value != null)
            {
                string? pilotIdStr = shtIndStand.Cells[r, IS.PilotID]?.Value?.ToString();
                int? pilotId = int.TryParse(pilotIdStr, out int pidVal) ? pidVal : null;
                int p = pilotId.HasValue ? FindPilotRowByID(pilotId.Value.ToString()) : -1;

                double? score = double.TryParse(shtIndStand.Cells[r, IS.Score]?.Value?.ToString(), out double scr) ? scr : null;

                object?[] rounds = [.. IS.Rounds.Select(col => shtIndStand.Cells[r, col]?.Value)];

                int? civlId = (p > 0 && int.TryParse(shtPilots?.Cells[p, Plts.CIVLId]?.Value?.ToString(), out int cId)) ? cId : null;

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

            // Step 2: Sort by score ascending (nulls go last)
            pilotRecords = [.. pilotRecords.OrderBy(p => p.Score ?? double.MaxValue)];

            // Step 3: Assign ranks
            int rank = 1;
            double? prevScore = null;
            int displayedRank = 1;

            // Step 4: Clear existing data
            for (int row = 2; row < 1000; row++)
                for (int col = 1; col <= 25; col++)
                    shtCIVLO.Cells[row, col].Clear();

            // Step 5: Write CIVL report
            r = 2;
            foreach (var pilot in pilotRecords)
            {
                if (prevScore != null && pilot.Score == prevScore)
                {
                    // tie, keep same displayedRank
                }
                else
                {
                    displayedRank = rank;
                }

                shtCIVLO.Cells[r, CO.Rank].Value = displayedRank;
                shtCIVLO.Cells[r, CO.PilotID].Value = pilot.PilotID;
                shtCIVLO.Cells[r, CO.Score].Value = pilot.Score;

                for (int i = 0; i < pilot.Rounds.Length && i < CO.Rounds.Count; i++)
                    shtCIVLO.Cells[r, CO.Rounds[i]].Value = pilot.Rounds[i];

                shtCIVLO.Cells[r, CO.FName].Value = pilot.FirstName;
                shtCIVLO.Cells[r, CO.LName].Value = pilot.LastName;
                shtCIVLO.Cells[r, CO.Nation].Value = pilot.Nation;
                shtCIVLO.Cells[r, CO.Gender].Value = pilot.Gender;
                shtCIVLO.Cells[r, CO.Glider].Value = pilot.Glider;
                shtCIVLO.Cells[r, CO.Sponsor].Value = pilot.Sponsor;
                shtCIVLO.Cells[r, CO.CIVLId].Value = pilot.CIVLId;

                prevScore = pilot.Score;
                rank++;
                r++;
            }

            SaveWorkbook();
            MessageBox.Show("CIVL Report Created with Rankings.", "CIVL Report", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }



        // Class to store pilot data
        public class PilotRecord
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
            //MakeCIVLReports();
        }

        #endregion



        private void Setup_Click(object sender, EventArgs e)
        {

        }
        #region Texair Anemometer

        private CancellationTokenSource? aneTokenSource;
        private readonly List<byte> aneBuffer = [];
        private async void StartAnemometerPolling()
        {
            aneTokenSource = new CancellationTokenSource();
            CancellationToken token = aneTokenSource.Token;

            try
            {
                while (!token.IsCancellationRequested)
                {
                    int bytesAvailable = AnePort.BytesToRead;

                    if (bytesAvailable > 0)
                    {
                        // Read everything currently in the port
                        byte[] tempBuffer = new byte[bytesAvailable];
                        AnePort.Read(tempBuffer, 0, bytesAvailable);
                        aneBuffer.AddRange(tempBuffer);

                        // Try to extract packets while we have enough data
                        while (true)
                        {
                            int startIndex = aneBuffer.IndexOf(0x02); // STX

                            if (startIndex < 0)
                            {
                                // No STX at all, drop garbage
                                aneBuffer.Clear();
                                break;
                            }

                            // Not enough bytes for a full frame (10 bytes) yet
                            if (aneBuffer.Count - startIndex < 10)
                            {
                                // Drop bytes *before* the STX so we don't grow forever
                                if (startIndex > 0)
                                    aneBuffer.RemoveRange(0, startIndex);

                                break; // wait for more data
                            }

                            // Check ETX at position 9 from STX
                            if (aneBuffer[startIndex + 9] != 0x03)
                            {
                                // Bad frame; remove this STX and search again
                                aneBuffer.RemoveAt(startIndex);
                                continue;
                            }

                            // Extract 3 ASCII chars for speed and direction
                            var raw = aneBuffer.ToArray();
                            string windSpeedStr = Encoding.ASCII.GetString(raw, startIndex + 3, 3);
                            string windDirStr = Encoding.ASCII.GetString(raw, startIndex + 6, 3);

                            // Remove processed frame (everything up to and including ETX)
                            aneBuffer.RemoveRange(0, startIndex + 10);

                            if (int.TryParse(windSpeedStr, out int windSpeedTenths) &&
                                int.TryParse(windDirStr, out int windDir))
                            {
                                double windSpeed = windSpeedTenths / 10.0;
                                DateTime now = DateTime.Now;

                                // store in circular buffer
                                windBuffer?.AddSample(now, windSpeed, windDir);

                                SafeInvoke(() =>
                                {
                                    TxtWSpeed.Text = windSpeed.ToString("0.0") + " m/s";
                                    TxtWindSpeed.Text = windSpeed.ToString("0.0");
                                    TxtWDirection.Text = windDir.ToString() + "°";
                                    TxtWindDirection.Text = windDir.ToString();
                                    CompassControl2.WindDirection = windDir;
                                    CompassControl2.WindSpeed = windSpeed;

                                    if (ChkLogWindHistory.Checked)
                                    {
                                        WriteWindHistory(windSpeed, windDir);
                                    }
                                });
                            }
                            // if parse fails, ignore frame and continue
                        }
                    }

                    await Task.Delay(1000, token); // 1 Hz polling
                }
            }
            catch (TaskCanceledException)
            {
                // normal when stopping
            }
            catch (Exception ex)
            {
                SafeInvoke(() =>
                {
                    MessageBox.Show("Polling error: " + ex.Message);
                });
            }
        }

        private void SafeInvoke(Action action)
        {
            if (this.IsHandleCreated && !this.IsDisposed)
            {
                if (this.InvokeRequired)
                    this.Invoke(action);
                else
                    action();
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
                    AnePort.PortName = TxtWPort.Text;
                    AnePort.BaudRate = 9600;
                    AnePort.Parity = Parity.None;
                    AnePort.StopBits = StopBits.One;
                    AnePort.DataBits = 8;
                    AnePort.Handshake = Handshake.None;

                    AnePort.Open();
                    AnePort.DiscardInBuffer();
                    aneBuffer.Clear(); // Clear any leftover data
                    BtnLanded.Visible = true;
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
                BtnLanded.Visible = false;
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

            DateTime now = DateTime.Now;

            // Update live wind plot
            if (ChkPlotWind.Checked && windPlotForm?.Visible == true)
            {
                windPlotForm.AddDataPoint(now, windSpeed);
            }

            // Update judges display (if open)
            frmJudgeDisplay?.AddWindDataPoint(now, windSpeed);
            frmJudgeDisplay?.SetJudgesWindThreshold(maxWind);

            // Flush to disk
            windWriter.Flush();
        }

        private void StartWindLogging_old()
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
        private void StartWindLogging()
        {
            try
            {
                string? dname = Path.GetDirectoryName(TxtDataFile.Text);
                if (string.IsNullOrWhiteSpace(dname))
                {
                    MessageBox.Show("Please choose a data file first so I know where to put WindHistory-*.CSV.",
                                    "Wind logging", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    ChkLogWindHistory.Checked = false;
                    return;
                }

                string name = "WindHistory-" + DateTime.Now.ToString("yyyyMMdd") + ".CSV";
                currentWindLogFile = Path.Combine(dname, name);

                Directory.CreateDirectory(dname); // in case it doesn't exist
                bool fileExists = File.Exists(currentWindLogFile);

                // Load existing CSV into plot BEFORE we open for writing
                windPlotForm?.ResumeXAxis();
                if (windPlotForm != null && fileExists)
                    LoadWindHistoryForToday(currentWindLogFile);

                // Open for append with ReadWrite sharing so others can read while we log
                var fs = new FileStream(currentWindLogFile, FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
                windWriter = new StreamWriter(fs) { AutoFlush = true };
                windCsv = new CsvWriter(windWriter, CultureInfo.InvariantCulture);

                // Write header if it's a new/empty file
                if (!fileExists || new FileInfo(currentWindLogFile).Length == 0)
                {
                    windCsv.WriteHeader<WindHistoryRecord>();
                    windCsv.NextRecord();
                }
            }
            catch (Exception ex)
            {
                // Clean up on failure and revert checkbox
                try { windCsv?.Dispose(); } catch { /* ignore */ }
                try { windWriter?.Dispose(); } catch { /* ignore */ }
                windCsv = null;
                windWriter = null;

                MessageBox.Show($"Unable to start wind logging:\n{ex.Message}",
                                "Wind logging", MessageBoxButtons.OK, MessageBoxIcon.Error);
                ChkLogWindHistory.Checked = false;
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
                double.TryParse(SpnMaxWindSpeed.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double maxWind);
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
                            frmJudgeDisplay?.AddWindDataPoint(timestamp, speed);
                            frmJudgeDisplay?.SetJudgesWindThreshold(maxWind);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading wind history:\n" + ex.Message, "Load Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        public class WindSample
        {
            public DateTime Timestamp { get; init; }
            public double Speed { get; init; }
            public int Direction { get; init; }
        }
        public class WindCircularBuffer(int capacitySeconds)
        {
            private int capacitySeconds = capacitySeconds;
            private readonly List<WindSample> buffer = [];

            public void SetCapacity(int seconds)
            {
                capacitySeconds = seconds;

                // Trim old samples immediately
                if (buffer.Count > 0)
                {
                    DateTime newest = buffer.Last().Timestamp;
                    DateTime cutoff = newest.AddSeconds(-capacitySeconds);
                    buffer.RemoveAll(s => s.Timestamp < cutoff);
                }
            }

            public void AddSample(DateTime timestamp, double speed, int direction)
            {
                buffer.Add(new WindSample
                {
                    Timestamp = timestamp,
                    Speed = speed,
                    Direction = direction
                });

                DateTime cutoff = timestamp.AddSeconds(-capacitySeconds);
                buffer.RemoveAll(s => s.Timestamp < cutoff);
            }

            public List<WindSample> GetWindow(DateTime landingTime, TimeSpan pre, TimeSpan post)
            {
                DateTime start = landingTime - pre;
                DateTime end = landingTime + post;

                return [.. buffer.Where(s => s.Timestamp >= start && s.Timestamp <= end)];
            }
        }


        private void BtnLanded_Click(object sender, EventArgs e)
        {
            // If we have no buffer (e.g. anemometer never started) just bail out
            if (windBuffer == null)
                return;

            // “Landing time” is when the button is pressed
            DateTime landingTime = DateTime.Now;

            // Window before/after landing in seconds (from NumericUpDowns)
            int preSeconds = (int)SpnPreLanding.Value;
            int postSeconds = (int)SpnPostLanding.Value;

            // Get samples in the requested window
            var samples = windBuffer.GetWindow(
                landingTime,
                TimeSpan.FromSeconds(preSeconds),
                TimeSpan.FromSeconds(postSeconds));

            // If there’s no data in that window, leave the boxes for manual entry
            if (samples == null || samples.Count == 0)
                return;

            // Compute stats
            double avg = samples.Average(s => s.Speed);
            double max = samples.Max(s => s.Speed);
            double min = samples.Min(s => s.Speed);

            // Fill the textboxes – 1 decimal place, invariant culture
            TxtAvgLandingWind.Text = avg.ToString("0.0", CultureInfo.InvariantCulture);
            TxtMaxLanding.Text = max.ToString("0.0", CultureInfo.InvariantCulture);
            TxtMinLanding.Text = min.ToString("0.0", CultureInfo.InvariantCulture);

            // --- NEW: if over the wind limit, snapshot this window for later CSV saving ---
            double maxLimit = (double)SpnMaxWindSpeed.Value;

            if (max > maxLimit)
            {
                // Deep copy so further anemometer updates don’t affect it
                _pendingLandingWindow = [.. samples
                    .Select(s => new WindSample
                    {
                        Timestamp = s.Timestamp,
                        Speed = s.Speed,
                        Direction = s.Direction
                    })];

                _pendingLandingTime = landingTime;
            }
            else
            {
                // Not over limit: clear any previous pending snapshot
                _pendingLandingWindow = null;
                _pendingLandingTime = null;
            }
        }
        private void SavePendingWindSnapshotCsv()
        {
            if (_pendingLandingWindow == null || !_pendingLandingTime.HasValue)
                return;

            // We need pilot number and round
            if (!int.TryParse(txtPilotNumber.Text, out int pilotNumber))
                return;

            int round = (int)theRound.Value;

            string? dname = Path.GetDirectoryName(TxtDataFile.Text);
            if (string.IsNullOrWhiteSpace(dname))
                return;

            string hhmmss = _pendingLandingTime.Value.ToString("HHmmss");
            string fileName = $"WR-{pilotNumber}-{round}-{hhmmss}.csv";
            string fullPath = Path.Combine(dname, fileName);

            try
            {
                using var writer = new StreamWriter(fullPath);
                using var csv = new CsvWriter(writer, CultureInfo.InvariantCulture);

                // Header
                csv.WriteField("Timestamp");
                csv.WriteField("Speed_mps");
                csv.WriteField("Direction_deg");
                csv.NextRecord();

                foreach (var s in _pendingLandingWindow)
                {
                    csv.WriteField(s.Timestamp.ToString("yyyy-MM-dd HH:mm:ss"));
                    csv.WriteField(s.Speed.ToString("0.0", CultureInfo.InvariantCulture));
                    csv.WriteField(s.Direction);
                    csv.NextRecord();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error writing wind record file:\n{ex.Message}",
                                "Wind Record", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                // Clear snapshot so we don’t accidentally reuse it
                _pendingLandingWindow = null;
                _pendingLandingTime = null;
            }
        }





        #endregion

        #region Reports
        private void ParaglidingAccuracyWebsiteToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Process.Start(new ProcessStartInfo
            {
                FileName = "https://paragliding-accuracy.com/index.php/tools/",
                UseShellExecute = true
            });
        }

        private void OverallRoundToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallR{round}.xlsx created.", 3000, "🧒");

        }

        private void OverallFemaleToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallFemaleToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallFemaleR{round}.xlsx created.", 3000, "🧒");
        }

        private void OverallJuniorToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallJuniorToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallJuniorR{round}.xlsx created.", 3000, "🧒");
        }

        private void OverallMasterToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallMasterToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallMasterR{round}.xlsx created.", 3000, "🧒");
        }

        private void CompetitionOverallToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallLongToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallR{round}.xlsx created.", 3000, "🧒");
        }

        private void CompetitionTeamToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLTeamOverallFinalFormat(shtIndStand!, shtPilots!, shtTeamStanding!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallTeamR{round}.xlsx created.", 3000, "🧒");
        }

        private void CompetitionFemaleToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallLongFemaleToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallFemaleR{round}.xlsx created.", 3000, "🧒");
        }

        private void CompetitionJuniorToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallLongJuniorToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallJuniorR{round}.xlsx created.", 3000, "🧒");
        }

        private void CompetitionMasterToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallLongMasterToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"CIVLOverallMasterR{round}.xlsx created.", 3000, "🧒");
        }

        private void CreateAllToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int round = (int)theRound.Value;
            string compFolder = Path.GetDirectoryName(TxtDataFile.Text)!;

            CIVLReports.ExportCIVLOverallToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallFemaleToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallJuniorToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallMasterToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallLongToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLTeamOverallFinalFormat(shtIndStand!, shtPilots!, shtTeamStanding!, round, compFolder);
            CIVLReports.ExportCIVLOverallLongFemaleToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallLongJuniorToFile(shtIndStand!, shtPilots!, round, compFolder);
            CIVLReports.ExportCIVLOverallLongMasterToFile(shtIndStand!, shtPilots!, round, compFolder);
            _ = ToastManager.Show(this, $"All CIVL Reports Generated.", 3000, "🧒");



        }
        private bool _isPrinting;

        private void PrintToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (_isPrinting) return;
            _isPrinting = true;
            printToolStripMenuItem.Enabled = false;

            string? tempPdfPath = null;

            try
            {
                if (shtFlyingOrder == null)
                {
                    MessageBox.Show("Flying order sheet not loaded.", "Print Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (PrinterSettings.InstalledPrinters == null || PrinterSettings.InstalledPrinters.Count == 0)
                    throw new InvalidOperationException("No printers are installed on this system.");

                PredefinedFontsAndChars.ErrorFontName = "Arial";

                // Build + render PDF with MigraDoc
                var doc = BuildFlyingOrderPdf();
                tempPdfPath = Path.Combine(Path.GetTempPath(), $"FlyingOrder_{DateTime.Now:yyyyMMdd_HHmmss}.pdf");

#pragma warning disable CS0618
                var renderer = new MigraDoc.Rendering.PdfDocumentRenderer(true) { Document = doc };
#pragma warning restore CS0618
                renderer.RenderDocument();
                renderer.PdfDocument.Save(tempPdfPath);

                // Print with PdfiumViewer (silent)
                using var pdfDoc = PdfiumViewer.PdfDocument.Load(tempPdfPath);
                using var printDoc = pdfDoc.CreatePrintDocument();
                // optional: force a specific printer
                // printDoc.PrinterSettings = new PrinterSettings { PrinterName = "Your Printer" };

                printDoc.PrintController = new StandardPrintController(); // no UI
                printDoc.DefaultPageSettings.Landscape = false;
                printDoc.DefaultPageSettings.Margins = new Margins(20, 20, 20, 20); // hundredths of an inch
                printDoc.Print();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Printing failed: {ex.Message}", "Print Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (!string.IsNullOrWhiteSpace(tempPdfPath))
                    try { File.Delete(tempPdfPath); } catch { /* ignore */ }

                printToolStripMenuItem.Enabled = true;
                _isPrinting = false;
            }
        }

        private Document BuildFlyingOrderPdf()
        {
            Document doc = new();

            var normalStyle = doc.Styles["Normal"];
            if (normalStyle != null)
                normalStyle.Font.Name = "Arial";

            Section section = doc.AddSection();

            // Find first non-empty cell in row 1 as title
            string pageTitle = "Flying Order";

            foreach (var mergedCell in shtFlyingOrder!.MergedCells)
            {
                var range = shtFlyingOrder.Cells[mergedCell];
                if (range.Start.Row == 1)
                {
                    string text = range[1, 1].Text;
                    if (!string.IsNullOrWhiteSpace(text) && !text.StartsWith('#'))
                    {
                        pageTitle = text;
                        break;
                    }
                }
            }

            // If no merged title found, optionally search individual row 1 cells as backup
            if (pageTitle == "Flying Order")
            {
                int lastCol = shtFlyingOrder.Dimension.End.Column;
                for (int col = 1; col <= lastCol; col++)
                {
                    var text = shtFlyingOrder.Cells[1, col].Text;
                    if (!string.IsNullOrWhiteSpace(text) && !text.StartsWith('#'))
                    {
                        pageTitle = text;
                        break;
                    }
                }
            }

            // Add title
            Paragraph title = section.AddParagraph(pageTitle);
            title.Format.Font.Size = 14;
            title.Format.Font.Bold = true;
            title.Format.Alignment = ParagraphAlignment.Center;
            title.Format.SpaceAfter = "0.5cm";

            // Build table
            Table table = section.AddTable();
            table.Borders.Width = 0.5;

            double[] colWidths = [1.5, 4.0, 3.0, 1.5, 1.5, 1.5, 1.5, 1.5];
            int colCount = colWidths.Length;

            for (int c = 0; c < colCount; c++)
            {
                Column col = table.AddColumn($"{colWidths[c]}cm");
                col.Format.Alignment = ParagraphAlignment.Left;
            }

            // Row 2 titles
            Row headerRow = table.AddRow();
            headerRow.Shading.Color = DocColor.FromRgb(211, 211, 211);
            for (int c = 0; c < colCount; c++)
            {
                string text = shtFlyingOrder.Cells[2, c + 1].Text;
                var p = headerRow.Cells[c].AddParagraph(text);
                p.Format.Font.Name = "Arial";
                p.Format.Font.Bold = true;
            }

            // Data rows
            for (int r = 3; r <= shtFlyingOrder.Dimension.End.Row; r++)
            {
                Row row = table.AddRow();
                for (int c = 0; c < colCount; c++)
                {
                    string text = shtFlyingOrder.Cells[r, c + 1].Text;
                    var p = row.Cells[c].AddParagraph(text);
                    p.Format.Font.Name = "Arial";
                }
            }

            return doc;
        }
        #endregion
        #region Knockout



        private void ToggleKOControls(bool enabled)
        {
            //SpnFirstKO.Enabled = enabled;
            SpnCut1.Enabled = enabled;
            SpnCut2.Enabled = enabled;
            SpnCut3.Enabled = enabled;
        }

        private void SpnFirstKO_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.FirstKORnd = (int)SpnFirstKORnd.Value;
            Properties.Settings.Default.Save();
        }

        private void SpnCut1_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.Cut1 = (int)SpnCut1.Value;
            Properties.Settings.Default.Save();
        }

        private void SpnCut2_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.Cut2 = (int)SpnCut2.Value;
            Properties.Settings.Default.Save();
        }

        private void SpnCut3_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.Cut3 = (int)SpnCut3.Value;
            Properties.Settings.Default.Save();
        }
        private async void BtnApplyKnockout_Click(object sender, EventArgs e)
        {
            if (shtIndStand == null || shtFStanding == null || shtJStanding == null ||
                shtMStanding == null || shtTeamStanding == null || shtFlyingOrder == null ||
                shtPilots == null || shtIndividualRaw == null || shtCountry == null)
            {
                _ = ToastManager.Show(this, "One or more sheets are not loaded.", 3000, "⚠");
                return;
            }

            var processor = new KnockoutProcessor(
                shtIndStand, shtFStanding, shtJStanding,
                shtMStanding,              // ✅ Master standing in correct position
                shtTeamStanding,
                shtFlyingOrder,
                shtPilots,
                shtIndividualRaw,
                shtCountry)
            {
                SaveWorkbookHook = SaveWorkbook,
                LoadAllDataHook = LoadAllData
            };

            int round = (int)theRound.Value;
            int cutoff = round switch
            {
                7 or 8 => (int)SpnCut1.Value,
                9 or 10 => (int)SpnCut2.Value,
                11 or 12 => (int)SpnCut3.Value,
                _ => 0
            };

            // ✅ Await the async knockout method

            var result = await processor.ApplyKnockout(cutoff, round, (int)SpnFirstKORnd.Value, ChkFOR.Checked);

            string icon = result.Success ? "✔" : "⚠";
            System.Drawing.Color color = result.Success ? System.Drawing.Color.SeaGreen : System.Drawing.Color.Firebrick;

            await ToastManager.Show(this, result.Message, 3000, iconText: icon);
        }
        #endregion



        private void SpnLastTeamRnd_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.LastTeamRound = (int)SpnLastTeamRnd.Value;
            Properties.Settings.Default.Save();
        }

        private void SpnFirstKORnd_ValueChanged(object sender, EventArgs e)
        {
            Properties.Settings.Default.FirstKORnd = (int)SpnFirstKORnd.Value;
            Properties.Settings.Default.Save();
        }

        private void ChkKnockout_CheckedChanged_1(object sender, EventArgs e)
        {
            bool enabled = ChkKnockout.Checked;
            ChkKnockout.Text = enabled ? "Knockout" : "No Knockout";
            SpnCut1.Visible = enabled;
            SpnCut2.Visible = enabled;
            SpnCut3.Visible = enabled;
            SpnFirstKORnd.Visible = enabled;
            SpnLastTeamRnd.Visible = enabled;
            BtnApplyKnockout.Visible = enabled;
            label24.Visible = enabled;
            label28.Visible = enabled;
            label29.Visible = enabled;
            label30.Visible = enabled;
            label31.Visible = enabled;
            Properties.Settings.Default.KOenable = enabled;
            Properties.Settings.Default.Save();
        }

        private void label39_Click(object sender, EventArgs e)
        {

        }
    }
}