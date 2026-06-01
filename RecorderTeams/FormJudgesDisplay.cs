using OxyPlot.Annotations;
using OxyPlot.Series;
using OxyPlot.WindowsForms;
using OxyPlot;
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
using static RecorderTeams.FormJudgesDisplay;
using static RecorderTeams.MainForm;
using OxyPlot.Axes;

namespace RecorderTeams
{
    public partial class FormJudgesDisplay : Form
    {
        private PlotView? judgesPlotView;
        private LineSeries? judgesWindSeries;
        private readonly List<DataPoint> judgesDataPoints = [];
        private LineAnnotation? judgesThresholdLine;
        public FormJudgesDisplay()
        {
            InitializeComponent();
            
            LoadFormLocation();
            CtrlJudgePad.CenterShadingColor = Color.FromName(Properties.Settings.Default.PadDC);
            InitializeJudgesWindChart(); // <== add this line here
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

        #region plot graph
        private void InitializeJudgesWindChart()
        {
            judgesPlotView = new PlotView
            {
                Dock = DockStyle.Fill,
                Model = new PlotModel { Title = "Wind Speed" }
            };

            // Axes
            judgesPlotView.Model.Axes.Add(new LinearAxis
            {
                Position = AxisPosition.Left,
                Title = "Speed (m/s)",
                Minimum = 0,
                Maximum = 10,
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot,
                AbsoluteMinimum = 0,   // Optional, to prevent autoscale override
                AbsoluteMaximum = 10   // Optional, to prevent autoscale override
            });


            judgesPlotView.Model.Axes.Add(new DateTimeAxis
            {
                Position = AxisPosition.Bottom,
                StringFormat = "HH:mm",
                Title = "Time",
                IntervalType = DateTimeIntervalType.Minutes,
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot
            });

            // Line series
            judgesWindSeries = new LineSeries
            {
                Color = OxyColors.DarkGreen,
                MarkerType = MarkerType.None,
                Title = "Wind Speed",
            };

            judgesPlotView.Model.Series.Add(judgesWindSeries);

            // Threshold annotation
            judgesThresholdLine = new LineAnnotation
            {
                Type = LineAnnotationType.Horizontal,
                Y = 0,
                Color = OxyColors.OrangeRed,
                LineStyle = LineStyle.Dash,
                StrokeThickness = 2,
                Text = "Max Wind",
                TextHorizontalAlignment = OxyPlot.HorizontalAlignment.Right
            };

            judgesPlotView.Model.Annotations.Add(judgesThresholdLine);

            PanelJGraph.Controls.Add(judgesPlotView);
        }
        public void AddWindDataPoint(DateTime timestamp, double windSpeed)
        {
            double x = DateTimeAxis.ToDouble(timestamp);
            judgesDataPoints.Add(new DataPoint(x, windSpeed));

            // Keep only the last 30 minutes of data
            double thirtyMinutesAgo = DateTimeAxis.ToDouble(DateTime.Now.AddMinutes(-30));
            judgesDataPoints.RemoveAll(dp => dp.X < thirtyMinutesAgo);

            judgesWindSeries?.Points.Clear();
            judgesWindSeries?.Points.AddRange(judgesDataPoints);

            // Lock X-axis to last 30 mins
            if (judgesPlotView?.Model != null)
            {
                var xAxis = judgesPlotView.Model.Axes.OfType<DateTimeAxis>().FirstOrDefault();
                if (xAxis != null)
                {
                    xAxis.Minimum = thirtyMinutesAgo;
                    xAxis.Maximum = x;
                }
            }

            judgesPlotView?.Model.InvalidatePlot(true);
        }

        public void SetJudgesWindThreshold(double maxSpeed)
        {
            if (judgesThresholdLine != null)
            {
                judgesThresholdLine.Y = maxSpeed;
                judgesPlotView?.Model.InvalidatePlot(false);
            }
        }




        #endregion










    }

}
