
using static RecorderTeams.MainForm;

namespace RecorderTeams
{
    public class ISFormat : IStandingFormat
    {
        public string SheetName => "IndividualStanding";
        public int Rank => 1;
        public int PilotID => 2;
        public int Name => 3;
        public static int Nation => 5;

        public int Team => 4;
        public static int Gender => 6;
        public static int Junior => 7;
        public static int Master => 8;

        public int Score => 9;

        public List<int> Rounds =>
        [
            10, 11, 12, 13, 14, 15,
            16, 17, 18, 19, 20, 21
        ];
    }
}


