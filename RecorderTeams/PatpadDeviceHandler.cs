using System;
using System.IO.Ports;
using System.Windows.Forms;

namespace RecorderTeams
{
    public class PatpadDeviceHandler
    {
        private readonly SerialPort port;
        private readonly FormJudgesDisplay displayForm;

        public PatpadDeviceHandler(FormJudgesDisplay form, string portName = "COM3", int baudRate = 9600)
        {
            displayForm = form;
            port = new SerialPort(portName, baudRate)
            {
                ReadTimeout = 1000,
                WriteTimeout = 500
            };
            port.DataReceived += OnDataReceived;
        }

        public void Open()
        {
            if (!port.IsOpen)
            {
                try
                {
                    port.Open();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to open COM port: " + ex.Message);
                }
            }
        }

        public void Close()
        {
            if (port.IsOpen)
            {
                try
                {
                    port.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to close COM port: " + ex.Message);
                }
            }
        }

        public void Start() => SendCommand("START");
        public void Stop() => SendCommand("STOP");
        public void Reset()
        {
            SendCommand("RESET");
            displayForm.Invoke(() =>
            {
                displayForm.TxtJScore.Text = "0";
                displayForm.CtrlJudgePad.ClearAllShades();
            });
        }

        private void SendCommand(string command)
        {
            if (port.IsOpen)
            {
                try
                {
                    port.WriteLine(command);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Failed to send command: " + ex.Message);
                }
            }
        }

        private void OnDataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            try
            {
                if (port.BytesToRead >= 8)
                {
                    byte[] buffer = new byte[8];
                    port.Read(buffer, 0, 8);
                    byte scoreValue = buffer[4];

                    displayForm.BeginInvoke((MethodInvoker)(() =>
                    {
                        displayForm.TxtJScore.Text = scoreValue.ToString();
                        displayForm.CtrlJudgePad.ClearAllShades();
                        displayForm.CtrlJudgePad.ShadeArea(scoreValue);
                    }));
                }
            }
            catch (Exception)
            {
                // Optional: log or show error message
                _ = ToastManager.Show(this, "Patpad data error", 3000, "🙈");
            }
        }
    }
}

