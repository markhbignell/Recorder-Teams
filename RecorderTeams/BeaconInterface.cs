namespace RecorderTeams
{
    internal interface IBeaconInterface
    {
        bool IsOpen(int p);
    }
    public class Port : IBeaconInterface
    {
        public System.IO.Ports.SerialPort beaconPort = new();

        public bool IsOpen(int port)
        {
            if (port == 1)
            {
                if (beaconPort.IsOpen) return true;
                else return false;
            }
            else return false;
        }
    }
}
