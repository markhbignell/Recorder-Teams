using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RecorderTeams
{
    public class COFormat
    {
        public int Rank => 1;
        public int PilotID => 2;
        public int Score => 3;

        // R1 to R12 start at column 4
        public int R1 => 4; public int R2 => 5; public int R3 => 6;
        public int R4 => 7; public int R5 => 8; public int R6 => 9;
        public int R7 => 10; public int R8 => 11; public int R9 => 12;
        public int R10 => 13; public int R11 => 14; public int R12 => 15;

        public int FName => 16;
        public int LName => 17;
        public int Nation => 18;
        public int Gender => 19;
        public int Glider => 20;
        public int Sponsor => 21;
        public int CIVLId => 22;

        public List<int> Rounds =>
        [
            R1, R2, R3, R4, R5, R6,
            R7, R8, R9, R10, R11, R12
        ];
    }
}

