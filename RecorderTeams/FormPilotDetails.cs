
using OfficeOpenXml;
using System.Globalization;
using System.Windows.Forms;

namespace RecorderTeams
{
    public partial class FrmPilotDetails : Form
    {
        public string? PilotName = "";
        public string Fpath = "";
        private readonly ExcelPackage package;
        private readonly ExcelWorksheet pilotSheet;
        private readonly ExcelWorksheet countrySheet;
        private int sheetRow;
        private int pilotNumber;
        public bool add = false;
        private static readonly PFormat Plts = new();
        private static readonly TFormat Teams = new();
        // app folder
        public string appDirectory = AppDomain.CurrentDomain.BaseDirectory;
        public string flagsDirectory = "";

        public FrmPilotDetails(ExcelPackage wb, ExcelWorksheet shtPilots, ExcelWorksheet countrySheet)
        {
            InitializeComponent();
            this.pilotSheet = shtPilots;
            this.countrySheet = countrySheet;
            this.sheetRow = 0;
            this.package = wb;
            this.pilotNumber = 0;

        }
        private void FillCountryCombo()
        {
            //fill country combo
            CmboCountry.Items.Clear();
            int row = 3;
            while ((countrySheet.Cells[row, Teams.Nation].Value) != null)
            {
                if(!CmboCountry.Items.Contains((string)countrySheet.Cells[row, Teams.Nation].Value))
                {
                    CmboCountry.Items.Add((string)countrySheet.Cells[row, Teams.Nation].Value);
                    
                }
                row++;
            }
        }
        
        private void FillTeamCombo()
        {
            //fill country combo
            CmboTeam.Items.Clear();
            int row = 3;
            while ((countrySheet.Cells[row, Teams.Name].Value) != null)
            {
                CmboTeam.Items.Add((string)countrySheet.Cells[row, Teams.Name].Value);
                row++;
            }
        }
        private void FrmPilotDetails_Load(object sender, EventArgs e)
        {
            flagsDirectory = Path.Combine(appDirectory, "Flags");
            FillCountryCombo();
            FillTeamCombo();
            //update fields
            if (add == true)
            {
                //add record
                pilotSheet.Cells["B1"].Formula = "count(A3:A1000)";
                pilotSheet.Cells["A1"].Formula = "MAX(A3:A1000)";

                package?.Workbook.Calculate();

                sheetRow = Convert.ToInt32(pilotSheet.Cells["B1"].Value) + 3;
                pilotNumber = Convert.ToInt32(pilotSheet.Cells["A1"].Value) + 1;
            }
            else
            {
                if (add == false)
                {
                    //edit record
                    // get existing details
                    sheetRow = 3;
                    while ((pilotSheet.Cells[sheetRow, Plts.Name].Value) != null)
                    {
                        if ((string)pilotSheet.Cells[sheetRow, Plts.Name].Value == PilotName)
                        {
                            //sheetRow = row;
                            if (pilotSheet.Cells[sheetRow, Plts.FName].Value == null) { TxtFName.Text = ""; }
                            else { TxtFName.Text = pilotSheet.Cells[sheetRow, Plts.FName].Value.ToString(); }

                            if (pilotSheet.Cells[sheetRow, Plts.LName].Value == null) { TxtLName.Text = ""; }
                            else { TxtLName.Text = pilotSheet.Cells[sheetRow, Plts.LName].Value.ToString(); }

                            CmboTeam.Text = (string)pilotSheet.Cells[sheetRow, Plts.Team].Value;
                            CmboCountry.Text = (string)pilotSheet.Cells[sheetRow, Plts.Nation].Value;
                            SpnTeamPos.Value = Convert.ToInt32(pilotSheet.Cells[sheetRow, Plts.TPos].Value);
                            if ((string)pilotSheet.Cells[sheetRow, Plts.Gender].Value == "F") { ChkFemale.Checked = true; }
                            if ((string)pilotSheet.Cells[sheetRow, Plts.Junior].Value == "Y") { ChkJunior.Checked = true; }
                            if ((string)pilotSheet.Cells[sheetRow, Plts.Master].Value == "Y") { ChkMaster.Checked = true; }

                            object cv = pilotSheet.Cells[sheetRow, Plts.DOB].Value;
                            // Parse the value as a DateTime
                            if (DateTime.TryParse(cv?.ToString(), out DateTime dateValue))
                            {
                                DOB.Value = dateValue;
                            }




                            //double bd = Convert.ToDouble(pilotSheet.Cells[sheetRow, Plts.DOB].Value);
                            //DateTime dateValue = DateTime.FromOADate(bd);
                            //DOB.Value = dateValue;

                            if (pilotSheet.Cells[sheetRow, Plts.FAIId].Value == null) { TxtFAI.Text = ""; }
                            else { TxtFAI.Text = pilotSheet.Cells[sheetRow, Plts.FAIId].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.CIVLId].Value == null) { TxtCIVL.Text = ""; }
                            else { TxtCIVL.Text = pilotSheet.Cells[sheetRow, Plts.CIVLId].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.WrpsRank].Value == null) { TxtRank.Text = ""; }
                            else { TxtRank.Text = pilotSheet.Cells[sheetRow, Plts.WrpsRank].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.NatId].Value == null) { TxtNatID.Text = ""; }
                            else { TxtNatID.Text = pilotSheet.Cells[sheetRow, Plts.NatId].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.ParaManufact].Value == null) { TxtParaManu.Text = ""; }
                            else { TxtParaManu.Text = pilotSheet.Cells[sheetRow, Plts.ParaManufact].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.ParaModel].Value == null) { TxtParaModel.Text = ""; }
                            else { TxtParaModel.Text = pilotSheet.Cells[sheetRow, Plts.ParaModel].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.ParaCert].Value == null) { TxtParaCert.Text = ""; }
                            else { TxtParaCert.Text = pilotSheet.Cells[sheetRow, Plts.ParaCert].Value.ToString(); }
                            if (pilotSheet.Cells[sheetRow, Plts.Sponsor].Value == null) { TxtSponsor.Text = ""; }
                            else { TxtSponsor.Text = pilotSheet.Cells[sheetRow, Plts.Sponsor].Value.ToString(); }
                            break;
                        }
                        sheetRow++;
                    }
                }


            }

        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            Close();
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {

            //save
            if (add == true)
            {
                pilotSheet.Cells[sheetRow, Plts.PilotID].Value = pilotNumber;

            }
            pilotSheet.Cells[sheetRow, Plts.FName].Value = TxtFName.Text;
            pilotSheet.Cells[sheetRow, Plts.LName].Value = TxtLName.Text;
            //pilotSheet.Cells[sheetRow, Plts.Name].Value = TxtFName.Text[..1] + " " + TxtLName.Text;
            pilotSheet.Cells[sheetRow, Plts.Name].Value = TxtFName.Text + " " + TxtLName.Text;
            pilotSheet.Cells[sheetRow, Plts.Team].Value = CmboTeam.Text;
            pilotSheet.Cells[sheetRow, Plts.Nation].Value = CmboCountry.Text;
            pilotSheet.Cells[sheetRow, Plts.TPos].Value = SpnTeamPos.Value;

            if (ChkFemale.Checked == true) { pilotSheet.Cells[sheetRow, Plts.Gender].Value = "F"; }
            else { pilotSheet.Cells[sheetRow, Plts.Gender].Value = "M"; }
            if (ChkJunior.Checked == true) { pilotSheet.Cells[sheetRow, Plts.Junior].Value = "Y"; }
            else { pilotSheet.Cells[sheetRow, Plts.Junior].Value = "N"; }
            if (ChkMaster.Checked == true) { pilotSheet.Cells[sheetRow, Plts.Master].Value = "Y"; }
            else { pilotSheet.Cells[sheetRow, Plts.Master].Value = "N"; }
            pilotSheet.Cells[sheetRow, Plts.DOB].Value = DOB.Value.ToShortDateString();

            pilotSheet.Cells[sheetRow, Plts.FAIId].Value = TxtFAI.Text;
            pilotSheet.Cells[sheetRow, Plts.CIVLId].Value = TxtCIVL.Text;
            pilotSheet.Cells[sheetRow, Plts.WrpsRank].Value = TxtRank.Text;
            pilotSheet.Cells[sheetRow, Plts.NatId].Value = TxtNatID.Text;
            pilotSheet.Cells[sheetRow, Plts.ParaManufact].Value = TxtParaManu.Text;
            pilotSheet.Cells[sheetRow, Plts.ParaModel].Value = TxtParaModel.Text;
            pilotSheet.Cells[sheetRow, Plts.ParaCert].Value = TxtParaCert.Text;
            pilotSheet.Cells[sheetRow, Plts.Sponsor].Value = TxtSponsor.Text;
            SaveWorkbook();
            add = false;
            Close();
        }
        private int SaveWorkbook()
        {
            if (IsFileLocked(Properties.Settings.Default.WorkBook))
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
        private void DOB_ValueChanged(object sender, EventArgs e)
        {
            DateTime dateOfBirth = DOB.Value;
            int now = int.Parse(DateTime.Now.ToString("yyyyMMdd"));
            int dob = int.Parse(dateOfBirth.ToString("yyyyMMdd"));
            int age = (now - dob) / 10000;
            int limit = Properties.Settings.Default.JuniorAge;
            if (age <= limit)
            {
                ChkJunior.Checked = true;
            }
            else
            {
                ChkJunior.Checked = false;
            }
            limit = Properties.Settings.Default.MasterAge;
            if (age >= limit)
            {
                ChkMaster.Checked = true;
            }
            else
            {
                ChkMaster.Checked = false;
            }

        }
        private static Bitmap CreateThumbnail(Image originalImage, int width, int height)
        {
            // Create a new bitmap with the desired size
            Bitmap thumbnail = new(width, height);

            // Draw the original image onto the new bitmap, resized proportionally
            using (Graphics graphics = Graphics.FromImage(thumbnail))
            {
                graphics.CompositingQuality = System.Drawing.Drawing2D.CompositingQuality.HighQuality;
                graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;

                graphics.DrawImage(originalImage, 0, 0, width, height);
            }

            return thumbnail;
        }
        private void CmboCountry_SelectedIndexChanged(object sender, EventArgs e)
        {
            foreach (string filePath in Directory.GetFiles(flagsDirectory, "*.png"))
            {
                string flagName = Path.GetFileNameWithoutExtension(filePath);
                if (flagName == CmboCountry.Text)
                {
                    Image flagImage = Image.FromFile(filePath);
                    Image thumbnail = CreateThumbnail(flagImage, 110, 60);
                    PbFlag.Image = thumbnail;

                    break;
                }
            }
        }

        private void BtnLookup_Click(object sender, EventArgs e)
        {
            ExcelPackage? ExcelFile;
            ExcelWorksheet? sht1;
            //string dataSource = Properties.Settings.Default.WorkBook;
            string? pilotRankings = Path.GetDirectoryName(Properties.Settings.Default.WorkBook) + "\\Pilots ranking list.xlsx";
            if (File.Exists(pilotRankings))
            {
                ExcelFile = new ExcelPackage(pilotRankings);
                //get the first worksheet in the workbook
                sht1 = ExcelFile.Workbook.Worksheets["Sheet1"];
                int r = 6;
                while ((sht1?.Cells[r, 3].Value) != null)
                {
                    string sname = (TxtFName.Text + " " + TxtLName.Text).ToLower();
                    string? fname = sht1.Cells[r, 3].Value.ToString();
                    if (fname != null) { fname = fname.ToLower(); }
                    if (fname == sname)
                    {
                        TxtCIVL.Text = sht1.Cells[r, 2].Value.ToString();
                        TxtRank.Text = sht1.Cells[r, 1].Value.ToString();
                        if(sht1.Cells[r, 4].Value.ToString() == "F")
                            ChkFemale.Checked = true;
                        break;
                    }
                    r++;
                }
                    

            }

        }
    }
}
