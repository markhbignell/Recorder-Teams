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

namespace RecorderTeams
{
    public partial class FormLanding : Form
    {
        private PictureBox? hoveredPictureBox = null; // Tracks the currently hovered PictureBox
        private bool isResizing = false;
        private Point lastCursorPosition;
        private readonly List<Panel> resizeHandles = [];
        private bool isDragging = false;
        private Point startPoint = new(0, 0);
        private bool isCtrlPressed = false;

        public FormLanding()
        {
            InitializeComponent();
            this.FormBorderStyle = FormBorderStyle.None;

            // Enable KeyPreview to capture key presses
            KeyPreview = true;
            KeyDown += FormLanding_KeyDown;
            KeyUp += FormLanding_KeyUp;

            // Assign PictureBox events dynamically
            AssignPictureBoxEvents();

            // Load form location and pad settings
            LoadFormLocation();

            string colorName = Properties.Settings.Default.PadDC;
            Color centerShadingColor = Color.FromName(colorName);
            PadLS.CenterShadingColor = centerShadingColor.IsKnownColor ? centerShadingColor : Color.Red; // Fallback
        }

        private void AssignPictureBoxEvents()
        {
            foreach (var control in this.Controls.OfType<PictureBox>())
            {
                if (control != null)
                {
                    control.MouseEnter += PictureBox_MouseEnter;
                    control.MouseLeave += PictureBox_MouseLeave;
                }
            }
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
            int x = Properties.Settings.Default.LSX;
            int y = Properties.Settings.Default.LSY;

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

        private void frmLanding_FormClosing(object sender, FormClosingEventArgs e)
        {
            // Save the current location of the form
            Properties.Settings.Default.LSX = this.Location.X;
            Properties.Settings.Default.LSY = this.Location.Y;
            Properties.Settings.Default.Save();
        }

        protected override void OnMove(EventArgs e)
        {
            base.OnMove(e);

            // Save the location of the form
            Properties.Settings.Default.LSX = this.Location.X;
            Properties.Settings.Default.LSY = this.Location.Y;
            Properties.Settings.Default.Save();
        }

        private void FormLanding_Load(object sender, EventArgs e)
        {

        }
        #endregion
        public void LoadLogo(PictureBox pBox, int width, int height, int pX, int pY, string imagePath)
        {
            pBox.Location = new Point(pX, pY); // Set the new location even if blank
            if (!string.IsNullOrEmpty(imagePath))
            {
                if (imagePath != null)
                {
                    try
                    {
                        // Load and resize the image
                        Image image = Image.FromFile(imagePath);
                        Image resizedImage = ResizeImage(image, width, height);

                        // Update the target PictureBox
                        pBox.Image?.Dispose(); // Dispose old image
                        pBox.Image = resizedImage;
                        pBox.Size = resizedImage.Size;
                        pBox.Location = new Point(pX, pY); // Set the new location 
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Error loading image: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }


                }
            }
        }

        private Image ResizeImage(Image img, int width, int height)
        {
            Bitmap bmp = new(width, height);
            using (Graphics graphics = Graphics.FromImage(bmp))
            {
                graphics.DrawImage(img, 0, 0, width, height);
            }
            return bmp;
        }

        #region Mouse Hover Logic
        private void PictureBox_MouseEnter(object? sender, EventArgs e)
        {
            if (sender is PictureBox pictureBox)
            {
                hoveredPictureBox = pictureBox;
            }
        }

        private void PictureBox_MouseLeave(object? sender, EventArgs e)
        {
            if (!isCtrlPressed && !isResizing)
            {
                RemoveResizeHandles();
            }
        }
        #endregion

        #region Key Press Logic
        private void FormLanding_KeyDown(object? sender, KeyEventArgs e)
        {
            if (e.Control)
            {
                isCtrlPressed = true; // Mark Ctrl as pressed
                if (hoveredPictureBox != null)
                {
                    AddResizeHandles(hoveredPictureBox);
                }
            }
        }

        private void FormLanding_KeyUp(object? sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.ControlKey)
            {
                isCtrlPressed = false; // Mark Ctrl as released

                // Remove handles only if resizing is not in progress
                if (!isResizing)
                {
                    RemoveResizeHandles();
                }
            }
        }
        #endregion

        #region Dragging Logic
        private void PictureBox_MouseDown(object sender, MouseEventArgs e)
        {
            // Prevent PictureBox dragging if resizing is in progress
            if (isResizing)
            {
                return; // Suppress event
            }

            if (sender is PictureBox && e.Button == MouseButtons.Left)
            {
                isDragging = true;
                startPoint = e.Location; // Capture starting point
            }
        }

        private void PictureBox_MouseMove(object sender, MouseEventArgs e)
        {
            // Prevent PictureBox movement if resizing is in progress
            if (isResizing)
            {
                return; // Suppress event
            }

            if (isDragging && sender is PictureBox pictureBox)
            {
                // Calculate new position
                pictureBox.Left += e.X - startPoint.X;
                pictureBox.Top += e.Y - startPoint.Y;
            }
        }

        private void PictureBox_MouseUp(object sender, MouseEventArgs e)
        {
            if (isResizing)
            {
                return; // Suppress event
            }

            if (isDragging && sender is PictureBox pictureBox)
            {
                isDragging = false;

                // Optionally save the new position
                SavePictureBoxPosition(pictureBox);
            }
        }

        private void SavePictureBoxPosition(PictureBox pictureBox)
        {
            string name = pictureBox.Name;
            Properties.Settings.Default[$"{name}_X"] = pictureBox.Left;
            Properties.Settings.Default[$"{name}_Y"] = pictureBox.Top;
            Properties.Settings.Default.Save();
        }
        #endregion


        #region Resize Handles
        private void AddResizeHandles(PictureBox pictureBox)
        {
            Console.WriteLine("Adding resize handles for PictureBox: " + pictureBox.Name);

            RemoveResizeHandles();

            var positions = new[]
            {
                new Point(pictureBox.Left - 5, pictureBox.Top - 5),
                new Point(pictureBox.Right - 5, pictureBox.Top - 5),
                new Point(pictureBox.Left - 5, pictureBox.Bottom - 5),
                new Point(pictureBox.Right - 5, pictureBox.Bottom - 5)
            };

            foreach (var position in positions)
            {
                Panel handle = new()
                {
                    Size = new Size(10, 10),
                    BackColor = Color.Red,
                    Location = position,
                    Cursor = Cursors.SizeNWSE,
                    Tag = pictureBox
                };

                handle.MouseDown += Handle_MouseDown;
                handle.MouseMove += Handle_MouseMove;
                handle.MouseUp += Handle_MouseUp;

                resizeHandles.Add(handle);
                Controls.Add(handle);
                handle.BringToFront();

                Console.WriteLine($"Handle created at position: {position}");
            }
        }

        private void RemoveResizeHandles()
        {
            Console.WriteLine("Attempting to remove resize handles...");

            if (isCtrlPressed || isResizing)
            {
                return;
            }

            foreach (var handle in resizeHandles)
            {
                Controls.Remove(handle);
                handle.Dispose();
            }
            resizeHandles.Clear();
        }
        #endregion

        #region Handle Resizing
        private void Handle_MouseDown(object? sender, MouseEventArgs e)
        {
            if (sender is Panel handle && handle.Tag is PictureBox)
            {
                isResizing = true;
                lastCursorPosition = e.Location;
            }
        }

        private void Handle_MouseMove(object? sender, MouseEventArgs e)
        {
            if (isResizing && sender is Panel handle && handle.Tag is PictureBox pictureBox)
            {
                // Calculate scaled movement
                const double scalingFactor = 2.0; // Adjust for smoother resizing
                int deltaX = (int)((e.X - lastCursorPosition.X) / scalingFactor);
                int deltaY = (int)((e.Y - lastCursorPosition.Y) / scalingFactor);

                // Calculate new dimensions with constraints
                const int maxWidth = 800; // Optional maximum width
                const int maxHeight = 600; // Optional maximum height

                int newWidth = Math.Clamp(pictureBox.Width + deltaX, 50, maxWidth);
                int newHeight = Math.Clamp(pictureBox.Height + deltaY, 50, maxHeight);

                // Apply new size
                pictureBox.Size = new Size(newWidth, newHeight);

                // Update last cursor position
                lastCursorPosition = e.Location;

                // Update handle positions to stay aligned with the PictureBox
                UpdateResizeHandles(pictureBox);
            }
        }

        private void Handle_MouseUp(object? sender, MouseEventArgs e)
        {
            if (isResizing && sender is Panel handle && handle.Tag is PictureBox pictureBox)
            {
                isResizing = false;

                // Resize the image to fit the new PictureBox size
                ResizePictureBoxImage(pictureBox);

                // Save the new size to settings
                SavePictureBoxSize(pictureBox);

                // Remove handles if Ctrl is not pressed
                if (!isCtrlPressed)
                {
                    RemoveResizeHandles();
                }
            }
        }

        private void UpdateResizeHandles(PictureBox pictureBox)
        {
            if (resizeHandles.Count == 4)
            {
                resizeHandles[0].Location = new Point(pictureBox.Left - 5, pictureBox.Top - 5); // Top-left
                resizeHandles[1].Location = new Point(pictureBox.Right - 5, pictureBox.Top - 5); // Top-right
                resizeHandles[2].Location = new Point(pictureBox.Left - 5, pictureBox.Bottom - 5); // Bottom-left
                resizeHandles[3].Location = new Point(pictureBox.Right - 5, pictureBox.Bottom - 5); // Bottom-right
            }
        }

        #endregion

        private void FormLanding_Leave(object sender, EventArgs e)
        {
            if (!isCtrlPressed && !isResizing)
            {
                RemoveResizeHandles();
            }
        }
        private static void ResizePictureBoxImage(PictureBox pictureBox)
        {
            if (pictureBox.Image == null) return;

            // Create a new bitmap with the PictureBox's new dimensions
            Bitmap resizedImage = new(pictureBox.Image, pictureBox.Size);

            // Dispose of the old image and assign the new resized image
            pictureBox.Image.Dispose();
            pictureBox.Image = resizedImage;
        }
        private static void SavePictureBoxSize(PictureBox pictureBox)
        {
            string name = pictureBox.Name;

            // Save dimensions to settings
            Properties.Settings.Default[$"{name}_Width"] = pictureBox.Width;
            Properties.Settings.Default[$"{name}_Height"] = pictureBox.Height;
            Properties.Settings.Default.Save();
        }
    }
}
