using System;
using System.IO.Ports;
using System.Timers;
using static RecorderTeams.MainForm;

namespace RecorderTeams
{
    public class AmdPoller(SerialPort port, AmdType amdType, Action<byte[]> onPacketReceived)
    {
        private readonly SerialPort _port = port ?? throw new ArgumentNullException(nameof(port));
        private readonly AmdType _amdType = amdType;
        private readonly Action<byte[]> _onPacketReceived = onPacketReceived ?? throw new ArgumentNullException(nameof(onPacketReceived));

        private System.Timers.Timer? _pollTimer;

        public void Start()
        {
            if (_pollTimer != null)
                return;

            _pollTimer = new System.Timers.Timer(80)
            {
                AutoReset = false
            }; // 80 ms interval
            _pollTimer.Elapsed += OnTimedPoll;
            _pollTimer.Start();
        }

        public void Stop()
        {
            if (_pollTimer == null)
                return;

            _pollTimer.Stop();
            _pollTimer.Elapsed -= OnTimedPoll;
            _pollTimer.Dispose();
            _pollTimer = null!;
        }

        private void OnTimedPoll(object? sender, ElapsedEventArgs e)
        {
            try
            {
                int frameSize = GetExpectedFrameSize(_amdType);

                if (_port.IsOpen && _port.BytesToRead >= frameSize)
                {
                    byte[] buffer = new byte[frameSize];
                    _port.Read(buffer, 0, frameSize);
                    _onPacketReceived.Invoke(buffer);
                }
            }
            catch
            {
                // Optional: log or handle error
            }
            finally
            {
                _pollTimer?.Start(); // Continue polling
            }
        }

        private static int GetExpectedFrameSize(AmdType type) => type switch
        {
            AmdType.Texair => 18,
            AmdType.Patpad => 8,
            _ => 8
        };
    }
}


