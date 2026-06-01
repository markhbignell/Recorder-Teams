using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace RecorderTeams
{
    public static class ToastManager
    {
        public static async Task Show(Form owner, string message, int durationMs = 2500, string? iconText = null)
        {
            Form toast = new()
            {
                FormBorderStyle = FormBorderStyle.None,
                ShowInTaskbar = false,
                StartPosition = FormStartPosition.Manual,
                TopMost = true,
                Size = new Size(300, 50),
                BackColor = Color.FromArgb(60, 60, 60),
                Opacity = 0,
            };

            Label label = new()
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9, FontStyle.Bold),
                Padding = new Padding(12, 10, 12, 10),
                BackColor = Color.Transparent,
                AutoSize = false,
                Text = string.IsNullOrWhiteSpace(iconText) ? message : $"{iconText}  {message}"
            };

            toast.Controls.Add(label);

            // Position bottom-right of parent form
            Point location = new(
                owner.Location.X + owner.Width - toast.Width - 20,
                owner.Location.Y + owner.Height - toast.Height - 40);
            toast.Location = location;

            owner.Invoke(() => toast.Show());

            while (toast.Opacity < 1)
            {
                toast.Opacity += 0.1;
                await Task.Delay(30);
            }

            await Task.Delay(durationMs);

            while (toast.Opacity > 0)
            {
                toast.Opacity -= 0.1;
                await Task.Delay(30);
            }

            try
            {
                if (owner is Form form && form.IsHandleCreated && !form.IsDisposed)
                {
                    form.Invoke(() =>
                    {
                        toast.Close();
                        toast.Dispose();
                    });
                }
                else
                {
                    // If the form is gone, just close without invoke
                    toast.Close();
                    toast.Dispose();
                }
            }
            catch
            {
                // If all else fails, safely dispose without crashing
                toast.Dispose();
            }
        }

        internal static Task Show(PatpadDeviceHandler patpadDeviceHandler, string v1, int v2, string v3)
        {
            _ = patpadDeviceHandler; _ = v1; _ = v2; _ = v3; // intent: unused (for now)
            return Task.FromException(new NotImplementedException()); // or Task.CompletedTask
        }

    }
}
