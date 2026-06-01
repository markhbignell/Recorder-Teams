using OfficeOpenXml;

namespace RecorderTeams
{
    public partial class FrmJudgeDetails : Form
    {
        private string oldName = " ";  //just in case they change it and I wont be able to save
        public bool add = false;
        private readonly ExcelPackage package;
        private readonly ExcelWorksheet judgeSheet;


        public FrmJudgeDetails(ExcelPackage wb, ExcelWorksheet judgeSheet)
        {
            InitializeComponent();
            this.judgeSheet = judgeSheet;
            this.package = wb;
        }

        private void FrmJudgeDetails_Load(object sender, EventArgs e)
        {
            oldName = TxtJudgeName.Text;
            ComboRole.Items.Clear();
            int i = 3;
            do
            {
                ComboRole.Items.Add((string)judgeSheet.Cells[i, 10].Value);
                i++;
            } while ((string)judgeSheet.Cells[i, 10].Value != null);
        }

        private void txtCIVL_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            Close();
        }

        private void btnSave_Click(object sender, EventArgs e)
        {
            //find country
            if (add == false)
            {
                int row = 2;
                do
                {
                    row++;
                } while (judgeSheet.Cells[row, 1].Value.ToString() != oldName);

                //Now save into the spreadsheet
                judgeSheet.Cells[row, 1].Value = TxtJudgeName.Text;
                judgeSheet.Cells[row, 2].Value = ComboRole.Text;
                judgeSheet.Cells[row, 3].Value = Convert.ToInt32(TxtCIVL.Text);

                package.Save();
            }
            this.DialogResult = DialogResult.OK;
            Close();
        }

        private void TxtCIVL_KeyPress(object sender, KeyPressEventArgs e)
        {
            const char Delete = (char)8;
            e.Handled = !Char.IsDigit(e.KeyChar) && e.KeyChar != Delete;
        }
    }
}
