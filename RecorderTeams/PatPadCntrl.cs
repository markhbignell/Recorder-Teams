using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace RecorderTeams
{
    public partial class PatPadCntrl : UserControl
    {
        private HashSet<int> shadedAreas = new HashSet<int>();
        [DefaultValue(typeof(Color), "Black")]
        public Color DrawingColor { get; set; } = Color.Black;
        [DefaultValue(typeof(Color), "Blue")]
        public Color ShadingColor { get; set; } = Color.Blue;
        [DefaultValue(typeof(Color), "Yellow")]
        public Color CenterShadingColor { get; set; } = Color.Yellow;

        public PatPadCntrl()
        {
            InitializeComponent();
        }

        private void PatPadCntrl_Load(object sender, EventArgs e)
        {
            this.DoubleBuffered = true;  // Reduce flicker
            this.ResizeRedraw = true;   // Redraw on resize
            DrawingColor = Color.FromName(Properties.Settings.Default.LandingForeColour);
        }
        public void ShadeArea(int reference)
        {
            if (!shadedAreas.Contains(reference))
            {
                shadedAreas.Add(reference);
                this.Invalidate(); // Trigger a redraw
            }
        }

        public void ClearShade(int reference)
        {
            if (shadedAreas.Contains(reference))
            {
                shadedAreas.Remove(reference);
                this.Invalidate(); // Trigger a redraw
            }
        }

        public void ClearAllShades()
        {
            shadedAreas.Clear();
            this.Invalidate(); // Trigger a redraw
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            Graphics g = e.Graphics;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

            int centerX = this.Width / 2;
            int centerY = this.Height / 2;
            int radiusStep = Math.Min(this.Width, this.Height) / 32; // Radius step for concentric circles

            // Draw 16 concentric circles
            using (Pen drawingPen = new Pen(DrawingColor))
            {
                for (int i = 1; i <= 16; i++)
                {
                    int radius = radiusStep * i;
                    g.DrawEllipse(drawingPen, centerX - radius, centerY - radius, radius * 2, radius * 2);
                }
            }

            // Shade areas as needed
            foreach (var reference in shadedAreas)
            {
                if (reference == 0)
                {
                    // Shade the center circle
                    using (Brush centerBrush = new SolidBrush(CenterShadingColor))
                    {
                        g.FillEllipse(centerBrush, centerX - radiusStep, centerY - radiusStep, radiusStep * 2, radiusStep * 2);
                    }
                }
                else if (reference >= 1 && reference <= 12)
                {
                    // Quadrant areas (1-12)
                    int ring = (reference - 1) / 4 + 1; // Determine which ring (1-4)
                    int quadrant = (reference - 1) % 4; // Determine which quadrant (0-3)
                    int startRadius = radiusStep * ring;
                    int endRadius = radiusStep * (ring + 1);
                    double startAngle = Math.PI / 4 + (Math.PI / 2 * quadrant);
                    double endAngle = startAngle + Math.PI / 2;

                    using (var path = new System.Drawing.Drawing2D.GraphicsPath())
                    {
                        path.AddArc(centerX - startRadius, centerY - startRadius, startRadius * 2, startRadius * 2, -(float)(startAngle * 180 / Math.PI), -(float)(90));
                        path.AddLine(
                            centerX + (int)(startRadius * Math.Cos(endAngle)),
                            centerY - (int)(startRadius * Math.Sin(endAngle)),
                            centerX + (int)(endRadius * Math.Cos(endAngle)),
                            centerY - (int)(endRadius * Math.Sin(endAngle)));
                        path.AddArc(centerX - endRadius, centerY - endRadius, endRadius * 2, endRadius * 2, -(float)(endAngle * 180 / Math.PI), 90);
                        path.CloseFigure();

                        using (Brush shadingBrush = new SolidBrush(ShadingColor))
                        {
                            g.FillPath(shadingBrush, path);
                        }
                    }
                }
                else if (reference >= 13)
                {
                    // Outer circular areas (13+)
                    int ring = reference - 12; // Ring beyond 4
                    int startRadius = radiusStep * (4 + ring - 1);
                    int endRadius = radiusStep * (4 + ring);

                    using (var path = new System.Drawing.Drawing2D.GraphicsPath())
                    {
                        path.AddArc(centerX - startRadius, centerY - startRadius, startRadius * 2, startRadius * 2, 0, 360);
                        path.AddArc(centerX - endRadius, centerY - endRadius, endRadius * 2, endRadius * 2, 360, -360);
                        path.CloseFigure();

                        using (Brush shadingBrush = new SolidBrush(ShadingColor))
                        {
                            g.FillPath(shadingBrush, path);
                        }
                    }
                }
            }

            // Draw quadrant lines starting at 45 degrees for circles 1 to 4
            int innerRadius = radiusStep; // Circle 1
            int outerRadius = radiusStep * 4; // Circle 4
            using (Pen drawingPen = new Pen(DrawingColor))
            {
                for (int i = 0; i < 4; i++)
                {
                    double angle = Math.PI / 4 + (Math.PI / 2 * i); // 45, 135, 225, 315 degrees in radians
                    int x1 = centerX + (int)(innerRadius * Math.Cos(angle));
                    int y1 = centerY - (int)(innerRadius * Math.Sin(angle));
                    int x2 = centerX + (int)(outerRadius * Math.Cos(angle));
                    int y2 = centerY - (int)(outerRadius * Math.Sin(angle));
                    g.DrawLine(drawingPen, x1, y1, x2, y2);
                }
            }
        }
        
    }
}
