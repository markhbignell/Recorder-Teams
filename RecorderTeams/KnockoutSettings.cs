using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RecorderTeams
{
    public class KnockoutSettings
    {
        public bool KnockoutEnabled { get; set; } = false;
        public int CutoffFirstKO { get; set; } = 7;
        public int CutoffR7R8 { get; set; } = 60;
        public int CutoffR9R10 { get; set; } = 40;
        public int CutoffR11R12 { get; set; } = 20;
    }
}
