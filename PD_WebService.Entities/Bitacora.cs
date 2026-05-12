using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Bitacora
    {
        public int IDBITACORAPOLIZA { get; set; }
        public DateTime FECHA { get; set; }
        public string RUTADOCUMENTO { get; set; }
        public int IDCATESTATUS { get; set; }
        public long IDPOLIZA { get; set; }
        public string NOMBREARCHIVO { get; set; }
    }
}
