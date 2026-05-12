using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Polizas
    {
        public long IdPoliza { get; set; }
        public int Firmadigital { get; set; }

        public int IDGENERICO { get; set; }
        public string psMensaje { get; set; }
        public string psNombreDocumento { get; set; }
        public string psRutaRTF { get; set; }
    }
}
