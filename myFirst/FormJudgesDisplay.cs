using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace myFirst
{
    public partial class FormJudgesDisplay : Form
    {
        public FormJudgesDisplay()
        {
            InitializeComponent();
            // Enable KeyPreview to capture key presses
            //KeyPreview = true;
            //KeyDown += FormJudgesDisplay_KeyDown;
            //KeyUp += FormJudgesDisplay_KeyUp;

            LoadFormLocation();
            CtrlJudgePad.CenterShadingColor = Color.FromName(Properties.Settings.Default.PadDC);
        }

        private void FormJudgesDisplay_Load(object sender, EventArgs e)
        {

        }
        #region Form moving code
        // Constants for moving the form
        public const int WM_NCLBUTTONDOWN = 0xA1;
        public const int HTCAPTION = 0x2;

        [DllImport("user32.dll")]
        public static extern int SendMessage(IntPtr hWnd, int Msg, int wParam, int lParam);

        [DllImport("user32.dll")]
        public static extern bool ReleaseCapture();
        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);

            // Enable dragging the form
            if (e.Button == MouseButtons.Left)
            {
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, HTCAPTION, 0);
            }
        }


        private void LoadFormLocation()
        {
            // Get the saved location
            int x = Properties.Settings.Default.JPX;
            int y = Properties.Settings.Default.JPY;

            // Validate if the saved location is within any screen's bounds
            var screen = Screen.FromPoint(new System.Drawing.Point(x, y));
            if (screen != null && screen.Bounds.Contains(new System.Drawing.Point(x, y)))
            {
                this.StartPosition = FormStartPosition.Manual;
                this.Location = new System.Drawing.Point(x, y);
            }
            else
            {
                // Fallback to the default center screen position
                this.StartPosition = FormStartPosition.CenterScreen;
            }
        }

        private void JDisplay_FormClosing(object sender, FormClosingEventArgs e)
        {
            // Save the current location of the form
            Properties.Settings.Default.JPX = this.Location.X;
            Properties.Settings.Default.JPY = this.Location.Y;
            Properties.Settings.Default.Save();
        }

        protected override void OnMove(EventArgs e)
        {
            base.OnMove(e);

            // Save the location of the form
            Properties.Settings.Default.JPX = this.Location.X;
            Properties.Settings.Default.JPY = this.Location.Y;
            Properties.Settings.Default.Save();
        }
        #endregion
    }
}
