using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OBDII
{
    public class DetectedError
    {
        public int Id { get; set; }
        public int SessionId { get; set; }
        public int DtcCodeId { get; set; }
        public int LfRequests { get; set; }
    }
}
