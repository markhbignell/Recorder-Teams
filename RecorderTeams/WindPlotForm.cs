using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using OxyPlot;
using OxyPlot.Series;
using OxyPlot.WindowsForms;
using OxyPlot.Axes;
using OxyPlot.Annotations;

namespace RecorderTeams
{
    public class WindPlotForm : Form
    {
        private readonly PlotView plotView;
        private readonly LineSeries windSeries;
        private readonly List<DataPoint> dataPoints = [];
        private readonly LineAnnotation? thresholdLine;
        private bool autoScaleEnabled = false;

        public WindPlotForm()
        {
            this.ShowInTaskbar = false;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.ControlBox = false; // <--- This removes the "X"
            Text = "Wind Speed Plot";
            Width = 800;
            Height = 450;

            plotView = new PlotView
            {
                Dock = DockStyle.Fill,
                Model = new PlotModel { Title = "Wind Speed" }
            };

            // Set up X axis (time)
            plotView.Model.Axes.Add(new DateTimeAxis
            {
                Position = AxisPosition.Bottom,
                StringFormat = "HH:mm:ss",
                Title = "Time",
                IntervalType = DateTimeIntervalType.Auto,
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot
            });

            // Set up Y axis (speed)
            plotView.Model.Axes.Add(new LinearAxis
            {
                Position = AxisPosition.Left,
                Title = "Speed (m/s)",
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot
            });

            // Wind speed line series
            windSeries = new LineSeries
            {
                Color = OxyColors.SkyBlue,
                MarkerType = MarkerType.Circle,
                MarkerSize = 3,
                MarkerStroke = OxyColors.DarkBlue,
                Title = "Wind Speed"
            };
            
            thresholdLine = new LineAnnotation
            {
                Type = LineAnnotationType.Horizontal,
                Y = 0, // placeholder, will update later
                Color = OxyColors.Red,
                LineStyle = LineStyle.Dash,
                StrokeThickness = 2,
                Text = "Max Wind",
                TextColor = OxyColors.Red,
                TextHorizontalAlignment = OxyPlot.HorizontalAlignment.Right,
                TextVerticalAlignment = VerticalAlignment.Top
            };
            plotView.Model.Series.Add(windSeries);
            plotView.Model.Annotations.Add(thresholdLine);
            Controls.Add(plotView);
        }

        public void AddDataPoint(DateTime timestamp, double windSpeed)
        {
            double x = DateTimeAxis.ToDouble(timestamp);
            dataPoints.Add(new DataPoint(x, windSpeed));

            const int maxPoints = 1000;
            if (dataPoints.Count > maxPoints)
                dataPoints.RemoveAt(0);

            windSeries.Points.Clear();
            windSeries.Points.AddRange(dataPoints);

            // If auto-scaling is enabled, let Y-axis scale dynamically
            if (autoScaleEnabled)
            {
                var yAxis = plotView.Model.Axes.OfType<LinearAxis>().FirstOrDefault(a => a.Position == AxisPosition.Left);
                if (yAxis != null)
                {
                    yAxis.Minimum = Double.NaN;
                    yAxis.Maximum = Double.NaN;
                }
            }

            plotView.Model.InvalidatePlot(true);
        }
        public void SetMaxWindThreshold(double maxSpeed)
        {
            if (thresholdLine != null)
            {
                thresholdLine.Y = maxSpeed;

                var yAxis = plotView.Model.Axes.OfType<LinearAxis>().FirstOrDefault(a => a.Position == AxisPosition.Left);
                if (yAxis != null)
                {
                    yAxis.Minimum = 0;
                    yAxis.Maximum = maxSpeed + 1;
                }

                autoScaleEnabled = true; // enable auto-scaling on future updates
                plotView.Model.InvalidatePlot(false);
            }
        }
        public void FreezeXAxis()
        {
            var xAxis = plotView.Model.Axes.OfType<DateTimeAxis>().FirstOrDefault();
            if (xAxis != null && dataPoints.Count > 0)
            {
                xAxis.Minimum = dataPoints.First().X;
                xAxis.Maximum = dataPoints.Last().X;
                plotView.Model.InvalidatePlot(false);
            }
        }
        public void ResumeXAxis()
        {
            var xAxis = plotView.Model.Axes.OfType<DateTimeAxis>().FirstOrDefault();
            if (xAxis != null)
            {
                xAxis.Minimum = Double.NaN;
                xAxis.Maximum = Double.NaN;
                plotView.Model.InvalidatePlot(false);
            }
        }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            e.Cancel = true;
            this.Hide(); // Hide instead of closing
        }
        protected override CreateParams CreateParams
        {
            get
            {
                const int CP_NOCLOSE_BUTTON = 0x200;
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CP_NOCLOSE_BUTTON;
                return cp;
            }
        }
    }
}
