namespace RecorderTeams
{
    public class Settings
    {
        private string _CompName = "FAI Scoring System";
        public string CompName
        {
            get { return _CompName; }
            set { _CompName = value; }
        }

        private string _WorkBook = "Blank.xls";
        public string WorkBook
        {
            get { return _WorkBook; }
            set { _WorkBook = value; }
        }

        private string _AMDPort = "COM3";
        public string AMDPort
        {
            get { return _AMDPort; }
            set { _AMDPort = value; }
        }
        // Find the app folder
        private string _Folder = @"C:\\";
        public string Folder
        {
            get { return _Folder; }
            set { _Folder = value; }
        }
        // Find the app folder
        private string _ScrBrdFolder = @"C:\\";
        public string ScrBrdFolder
        {
            get { return _ScrBrdFolder; }
            set { _ScrBrdFolder = value; }
        }
        private int _MaxTeamSize = 7;
        public int MaxTeamSize
        {
            get { return _MaxTeamSize; }
            set { _MaxTeamSize = value; }
        }
        private int _FemAllocation = 2;
        public int FemAllocation
        {
            get { return _FemAllocation; }
            set { _FemAllocation = value; }
        }
        private int _MaxScore = 1000;
        public int MaxScore
        {
            get { return _MaxScore; }
            set { _MaxScore = value; }
        }
        private int _ScoringTeamSize = 4;
        public int ScoringTeamSize
        {
            get { return _ScoringTeamSize; }
            set { _ScoringTeamSize = value; }
        }
        private float _MaxWindSpeed = 7;
        public float MaxWindSpeed
        {
            get { return _MaxWindSpeed; }
            set { _MaxWindSpeed = value; }
        }
        private string _BeaconPort = "COM10";
        public string BeaconPort
        {
            get { return _BeaconPort; }
            set { _BeaconPort = value; }
        }
        private int _DCTimout = 7;
        public int DCTimout
        {
            get { return _DCTimout; }
            set { _DCTimout = value; }
        }
        private int _WindHistory = 30;
        public int WindHistory
        {
            get { return _WindHistory; }
            set { _WindHistory = value; }
        }
        private int _CurrentRound = 1;
        public int CurrentRound
        {
            get { return _CurrentRound; }
            set { _CurrentRound = value; }
        }

        public int FirstPilot { get; set; } = 1;
    }
}
