using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Aprobacion
    {
        public int IDAPROBACIONPOLIZA { get; set; }
        public long IDPOLIZA { get; set; }
        public int IDUSUARIO { get; set; }
        public int IDCATESTATUS { get; set; }
        public string NOMBREARCHIVO { get; set; }
    }
}
