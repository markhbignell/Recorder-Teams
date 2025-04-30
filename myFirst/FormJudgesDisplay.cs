using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows.Forms;
using static myFirst.FormJudgesDisplay;
using static myFirst.MainForm;

namespace myFirst
{
    public partial class FormJudgesDisplay : Form
    {
        
        public FormJudgesDisplay()
        {
            InitializeComponent();
            
        LoadFormLocation();
            CtrlJudgePad.CenterShadingColor = Color.FromName(Properties.Settings.Default.PadDC);
        }

        private void FormJudgesDisplay_Load(object sender, EventArgs e)
        {
            patpad = new PatpadDeviceHandler(this);
            patpad.Open();
            patpad.Start(); // Optionally start on load
        }
        private PatpadDeviceHandler? patpad;

        private void FormJudgesDisplay_FormClosing(object sender, FormClosingEventArgs e)
        {
            patpad!.Stop();
            patpad!.Close();
        }
        #region Form moving code
        public class WindowSettings
        {
            public int X { get; set; }
            public int Y { get; set; }
        }
        //using System.Text.Json;

        public static class WindowSettingsManager
        {
            private static readonly string SettingsPath = "windowSettings.json";

            public static WindowSettings Load()
            {
                if (File.Exists(SettingsPath))
                {
                    try
                    {
                        var json = File.ReadAllText(SettingsPath);
                        return JsonSerializer.Deserialize<WindowSettings>(json) ?? new WindowSettings();
                    }
                    catch { }
                }
                return new WindowSettings(); // fallback
            }

            public static void Save(WindowSettings settings)
            {
                var json = JsonSerializer.Serialize(settings);
                File.WriteAllText(SettingsPath, json);
            }
        }
        private void LoadFormLocation()
        {
            var settings = WindowSettingsManager.Load();
            var point = new Point(settings.X, settings.Y);

            if (Screen.AllScreens.Any(s => s.Bounds.Contains(point)))
            {
                StartPosition = FormStartPosition.Manual;
                Location = point;
            }
            else
            {
                StartPosition = FormStartPosition.CenterScreen;
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            base.OnFormClosing(e);
            WindowSettingsManager.Save(new WindowSettings
            {
                X = this.Location.X,
                Y = this.Location.Y
            });
        }

        #endregion
    }
}
