using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using OxyPlot;
using OxyPlot.Series;
using OxyPlot.WindowsForms;
using OxyPlot.Axes;
using OxyPlot.Annotations;

namespace myFirst
{
    public class WindPlotForm : Form
    {
        private readonly PlotView plotView;
        private readonly LineSeries windSeries;
        private readonly List<DataPoint> dataPoints = new();
        private LineAnnotation? thresholdLine;

        public WindPlotForm()
        {
            this.ShowInTaskbar = false;
            this.FormBorderStyle = FormBorderStyle.SizableToolWindow;
            Text = "Wind Speed Plot";
            Width = 800;
            Height = 450;

            plotView = new PlotView
            {
                Dock = DockStyle.Fill,
                Model = new PlotModel { Title = "Wind Speed (m/s)" }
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

            plotView.Model.InvalidatePlot(true);
        }
        public void SetMaxWindThreshold(double maxSpeed)
        {
            if (thresholdLine != null)
            {
                thresholdLine.Y = maxSpeed;
                plotView.Model.InvalidatePlot(false);
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            e.Cancel = true;
            this.Hide(); // Hide instead of closing
        }
    }
}
