using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Documentos
    {
        public int idDocumento { get; set; }
        public string nombre { get; set; }
        public string descripcion { get; set; }
        public string rutaRTF { get; set; }
        public int estado { get; set; }
        public int idTipoDoc { get; set; }
        public int existe { get; set; } //Si existe entonces si lo asinga al usuario
        public string tipoDocumento { get; set; }
        public int llevaAprobacion { get; set; }
        public int llevaFirma { get; set; }
        public int firma { get; set; }
    }
}
