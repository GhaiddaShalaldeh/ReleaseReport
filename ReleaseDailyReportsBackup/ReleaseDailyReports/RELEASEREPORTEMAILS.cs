using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ReleaseDailyReports
{
    public class RELEASEREPORTEMAILS
    {
        public string email { get; set; }
        public string reports { get; set; }
        public static List<RELEASEREPORTEMAILS> reportemails { get; set; }
    }
}
