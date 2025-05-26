

using static myFirst.MainForm;

namespace myFirst
{
    public class FSFormat : IStandingFormat
    {
        public string SheetName => "FemaleStanding";
        public int Rank => 1;
        public int PilotID => 2;
        public int Name => 3;
        public int Team => 4;
        public int Score => 5;

        public List<int> Rounds => new()
        {
            6, 7, 8, 9, 10, 11,
            12, 13, 14, 15, 16, 17
        };
    }
}

