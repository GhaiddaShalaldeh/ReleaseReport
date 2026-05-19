using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ReleaseDailyReports
{
    public class releasereportselects
    {
        public string sqlstatment { get; set; }
        public string filename { get; set; }
        public static List<releasereportselects> reportselects { get; set; }
    }
}
