using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace myFirst
{
    public partial class CompassControl : UserControl
    {
        private float currentAngle = 0f;      // Smoothed angle
        private float targetAngle = 0f;       // Where we want to go
        private System.Windows.Forms.Timer? animationTimer;        // Timer for animation
        private const int animationInterval = 16; // ~60fps

        private double currentWindSpeed = 0;  // Current wind speed
        private double maxWindSpeed = 100;    // Default max limit

        [Browsable(true)]
        [Category("Behavior")]
        [Description("Direction of the wind (0 = North, in degrees).")]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public int WindDirection
        {
            get => (int)targetAngle;
            set
            {
                targetAngle = value % 360;
                StartAnimation();
            }
        }


        [Browsable(true)]
        [Category("Behavior")]
        [Description("Current wind speed.")]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public double WindSpeed
        {
            get => currentWindSpeed;
            set
            {
                if (Math.Abs(currentWindSpeed - value) > 0.01)
                {
                    currentWindSpeed = value;
                    Invalidate(); // this is correct and should be enough if needle isn't animating
                }
            }
        }

        [Browsable(true)]
        [Category("Behavior")]
        [Description("Maximum safe wind speed.")]
        [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
        public double MaxWindSpeed
        {
            get => maxWindSpeed;
            set => maxWindSpeed = value;
        }
        

        private void CompassControl_Load(object sender, EventArgs e)
        {
        
        }
        private int windDirection = 0; // In degrees (0 = North)


        private void StartAnimation()
        {
            if (animationTimer == null)
            {
                animationTimer = new System.Windows.Forms.Timer { Interval = animationInterval };
                animationTimer.Tick += AnimateNeedle;
            }

            animationTimer.Start();
        }

        private void AnimateNeedle(object? sender, EventArgs e)
        {
            const float step = 3f; // degrees per frame

            float diff = GetShortestAngleDiff(currentAngle, targetAngle);

            if (Math.Abs(diff) < step)
            {
                currentAngle = targetAngle;
                animationTimer?.Stop();
            }
            else
            {
                currentAngle = NormalizeAngle(currentAngle + Math.Sign(diff) * step);
            }

            Invalidate(); // trigger redraw
        }
        private float GetShortestAngleDiff(float from, float to)
        {
            float diff = (to - from + 540f) % 360f - 180f;
            return diff;
        }
        private float NormalizeAngle(float angle)
        {
            angle %= 360f;
            if (angle < 0) angle += 360f;
            return angle;
        }
        public CompassControl()
        {
            InitializeComponent();
            this.DoubleBuffered = true;
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            var g = e.Graphics;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

            int size = Math.Min(Width, Height);
            Point center = new Point(Width / 2, Height / 2);
            int radius = (int)(size * 0.25);

            // Draw compass circle
            g.DrawEllipse(Pens.Black, center.X - radius, center.Y - radius, radius * 2, radius * 2);

            // Scaled font for direction letters
            float fontSize = Math.Max(6, size * 0.07f);
            using var font = new Font("Arial", fontSize, FontStyle.Bold);
            SizeF labelSize = g.MeasureString("N", font);
            float labelMargin = 6;

            // Draw cardinal direction labels outside the circle
            g.DrawString("N", font, Brushes.Black,
                center.X - labelSize.Width / 2,
                center.Y - radius - labelSize.Height - labelMargin);

            g.DrawString("S", font, Brushes.Black,
                center.X - labelSize.Width / 2,
                center.Y + radius + labelMargin);

            g.DrawString("E", font, Brushes.Black,
                center.X + radius + labelMargin,
                center.Y - labelSize.Height / 2);

            g.DrawString("W", font, Brushes.Black,
                center.X - radius - labelSize.Width - labelMargin,
                center.Y - labelSize.Height / 2);

            // === Needle + Arrowhead ===
            double angleRad = (Math.PI / 180) * (currentAngle - 90);
            double cos = Math.Cos(angleRad);
            double sin = Math.Sin(angleRad);

            // Sizes for needle and arrow
            int shaftLength = (int)(radius * 0.7);
            int arrowOffset = (int)(radius * 0.05);
            int arrowLength = (int)(radius * 0.4);
            int arrowWidth = (int)(radius * 0.2);

            Point needleBase = center;

            Point shaftEnd = new Point(
                center.X + (int)(shaftLength * cos),
                center.Y + (int)(shaftLength * sin));

            Point arrowTip = new Point(
                center.X + (int)((shaftLength + arrowOffset + arrowLength) * cos),
                center.Y + (int)((shaftLength + arrowOffset + arrowLength) * sin));

            Point arrowBaseCenter = new Point(
                center.X + (int)((shaftLength + arrowOffset) * cos),
                center.Y + (int)((shaftLength + arrowOffset) * sin));

            Point arrowBaseLeft = new Point(
                arrowBaseCenter.X + (int)(arrowWidth / 2.0 * -sin),
                arrowBaseCenter.Y + (int)(arrowWidth / 2.0 * cos));

            Point arrowBaseRight = new Point(
                arrowBaseCenter.X + (int)(arrowWidth / 2.0 * sin),
                arrowBaseCenter.Y + (int)(arrowWidth / 2.0 * -cos));

            // Color selection based on wind speed
            bool overLimit = currentWindSpeed >= maxWindSpeed;
            Color needleColor = overLimit ? Color.Red : Color.Blue;

            using var needlePen = new Pen(needleColor, Math.Max(2, radius * 0.05f));
            using var needleBrush = new SolidBrush(needleColor);

            g.DrawLine(needlePen, needleBase, shaftEnd);
            g.FillPolygon(needleBrush, new[] { arrowTip, arrowBaseLeft, arrowBaseRight });

            // Optional: Draw center dot
            int centerDotSize = Math.Max(4, radius / 10);
            g.FillEllipse(Brushes.Black,
                center.X - centerDotSize / 2,
                center.Y - centerDotSize / 2,
                centerDotSize,
                centerDotSize);
        }

    }
}

