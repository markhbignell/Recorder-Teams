using OfficeOpenXml;
using System;
using System.IO;
using System.Windows.Forms;
using System.ComponentModel;

namespace RecorderTeams
{
    public enum CountryEditMode
    {
        Add,
        Edit
    }
    public partial class FrmCountryDetails : Form
    {
        private readonly ExcelPackage _package;
        private readonly ExcelWorksheet _countrySheet;
        private static readonly TFormat Teams = new();

        private string? _originalCountryName;
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public CountryEditMode Mode { get; set; } = CountryEditMode.Add;

        public FrmCountryDetails(ExcelPackage package, ExcelWorksheet countrySheet)
        {
            InitializeComponent();
            _package = package;
            _countrySheet = countrySheet;
        }

        private void FrmCountryDetails_Load(object sender, EventArgs e)
        {
            _originalCountryName = TxtName.Text;
        }

        private void TxtAllocated_KeyPress(object sender, KeyPressEventArgs e)
        {
            AllowOnlyDigits(e);
        }

        private void TxtDrawn_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            AllowOnlyDigits(e);
        }

        private static void AllowOnlyDigits(KeyPressEventArgs e)
        {
            const char backspace = (char)8;
            e.Handled = !char.IsDigit(e.KeyChar) && e.KeyChar != backspace;
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            Close();
        }

        private void BtnSave_Click_1(object sender, EventArgs e)
        {
            if (!ValidateInputs())
                return;

            if (Mode == CountryEditMode.Add)
                AddNewCountry();
            else
                UpdateExistingCountry();

            DialogResult = DialogResult.OK;
            Close();
        }

        private bool ValidateInputs()
        {
            if (string.IsNullOrWhiteSpace(TxtName.Text) || string.IsNullOrWhiteSpace(TxtSName.Text))
            {
                MessageBox.Show("Please fill in both full and short country names.", "Missing Data", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            return true;
        }

        private void AddNewCountry()
        {
            int row = 3;
            while (_countrySheet.Cells[row, Teams.Name]?.Value != null)
                row++;

            WriteCountryData(row);
        }

        private void UpdateExistingCountry()
        {
            int row = 3;
            while (!string.Equals(_countrySheet.Cells[row, Teams.Name]?.Value?.ToString(), _originalCountryName, StringComparison.OrdinalIgnoreCase))
            {
                row++;
                if (_countrySheet.Cells[row, Teams.Name]?.Value == null)
                {
                    MessageBox.Show("Original country not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            WriteCountryData(row);
        }

        private void WriteCountryData(int row)
        {
            _countrySheet.Cells[row, Teams.Name].Value = TxtName.Text;
            _countrySheet.Cells[row, Teams.Nation].Value = TxtSName.Text;
            _countrySheet.Cells[row, Teams.TSize].Value = Convert.ToInt32(SpnTeamSize.Value);
            _countrySheet.Cells[row, Teams.Drawn].Value = Convert.ToInt32(SpnDrawn.Value);

            if (SaveWorkbook())
            {
               // _ = ToastManager.Show(this, "✅ Country details saved", 2500);
            }
        }

        private bool SaveWorkbook()
        {
            string filePath = Properties.Settings.Default.WorkBook;

            if (IsFileLocked(filePath))
            {
                MessageBox.Show("The workbook is open in another program. Please close it and try again.", "File Locked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            //_package.Save();
            return true;
        }

        private static bool IsFileLocked(string filePath)
        {
            try
            {
                using FileStream stream = new(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                return false;
            }
            catch (IOException)
            {
                return true;
            }
        }
    }
}

