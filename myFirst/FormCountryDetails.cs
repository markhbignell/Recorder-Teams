using OfficeOpenXml;

namespace myFirst
{
    public partial class FrmCountryDetails : Form
    {
        private readonly ExcelPackage package;
        private readonly ExcelWorksheet countrySheet;
        private static readonly TFormat Teams = new();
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
                } while (countrySheet.Cells[row, Teams.Name].Value.ToString() != oldName);

                //Now save into the spreadsheet
                countrySheet.Cells[row, Teams.Name].Value = TxtName.Text;
                countrySheet.Cells[row, Teams.Nation].Value = TxtSName.Text;
                countrySheet.Cells[row, Teams.TSize].Value = Convert.ToInt32(SpnTeamSize.Value);
                countrySheet.Cells[row, Teams.Drawn].Value = Convert.ToInt32(SpnDrawn.Value);
                SaveWorkbook();
            }
            this.DialogResult = DialogResult.OK;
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
    }
}
