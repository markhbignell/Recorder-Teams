using OfficeOpenXml;

namespace myFirst
{
    public partial class FrmCountryDetails : Form
    {
        private readonly ExcelPackage package;
        private readonly ExcelWorksheet countrySheet;
        private string? oldName;  //just in case they change it and I wont be able to save
        public bool add = false;
        public FrmCountryDetails(ExcelPackage wb, ExcelWorksheet countrySheet)
        {
            InitializeComponent();
            this.countrySheet = countrySheet;
            this.package = wb;
        }

        private void FrmCountryDetails_Load(object sender, EventArgs e)
        {
            oldName = TxtName.Text;
        }

        private void TxtAllocated_KeyPress(object sender, KeyPressEventArgs e)
        {
            const char Delete = (char)8;
            e.Handled = !Char.IsDigit(e.KeyChar) && e.KeyChar != Delete;
        }

        private void TxtDrawn_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            const char Delete = (char)8;
            e.Handled = !Char.IsDigit(e.KeyChar) && e.KeyChar != Delete;
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            Close();
        }

        private void BtnSave_Click_1(object sender, EventArgs e)
        {
            //find country
            if (add == false)
            {
                int row = 2;
                do
                {
                    row++;
                } while (countrySheet.Cells[row, 2].Value.ToString() != oldName);

                //Now save into the spreadsheet
                countrySheet.Cells[row, 1].Value = Convert.ToInt32(TxtRank.Text);
                countrySheet.Cells[row, 2].Value = TxtName.Text;
                countrySheet.Cells[row, 3].Value = TxtSName.Text;
                countrySheet.Cells[row, 4].Value = Convert.ToInt32(TxtAllocated.Text);
                countrySheet.Cells[row, 5].Value = Convert.ToInt32(TxtDrawn.Text);
                package.Save();
            }
            this.DialogResult = DialogResult.OK;
            Close();
        }

        private void BtnCLookup_Click(object sender, EventArgs e)
        {
            ExcelPackage? ExcelFile;
            ExcelWorksheet? sht1;
            //string dataSource = Properties.Settings.Default.WorkBook;
            string? natRankings = Path.GetDirectoryName(Properties.Settings.Default.WorkBook) + "\\Nations ranking list.xlsx";
            if (File.Exists(natRankings))
            {
                ExcelFile = new ExcelPackage(natRankings);
                //get the first worksheet in the workbook
                sht1 = ExcelFile.Workbook.Worksheets["Worksheet"];
                int r = 6;
                while ((sht1?.Cells[r, 2].Value) != null)
                {
                    string sname = TxtName.Text;
                    //string? fname = sht1.Cells[r, 2].Value.ToString();
                    if (sht1.Cells[r, 2].Value.ToString() == sname)
                    {
                        TxtRank.Text = sht1.Cells[r, 1].Value.ToString();
                        break;
                    }
                    r++;
                }


            }
        }
    }
}
