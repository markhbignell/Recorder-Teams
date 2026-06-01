using System;
using System.IO.Ports;
using static RecorderTeams.MainForm;

namespace RecorderTeams
{
    public class AmdManager
    {
        private readonly SerialPort _port;
        private AmdPoller? _poller;
        private readonly AmdType _type;
        private readonly Action<byte[]> _onPacketReceived;

        public AmdManager(string portName, AmdType type, Action<byte[]> onPacketReceived)
        {
            _port = new SerialPort(portName, 9600, Parity.None, 8, StopBits.One)
            {
                Handshake = Handshake.None
            };
            _type = type;
            _onPacketReceived = onPacketReceived;
        }

        public void Start()
        {
            if (!_port.IsOpen)
            {
                _port.Open();
                _port.DiscardInBuffer();
            }

            _poller = new AmdPoller(_port, _type, _onPacketReceived);
            _poller.Start();
        }

        public void Stop()
        {
            _poller?.Stop();

            if (_port.IsOpen)
                _port.Close();
        }

        public bool IsOpen => _port.IsOpen;
    }
}

