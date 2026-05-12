using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class ParametrosGenerador
    { 
        public int idPoliza { get; set; }
        public int idCertificado { get; set; }
        public int aprobacion { get; set; }
        public int firma { get; set; }
        public string lote { get; set; }
        public int usuario { get; set; }
        public int idTipoDocumento { get; set; }
        public int idTipoDestinatario { get; set; }
        public int idTipoOperacion { get; set; }
        public int idProducto { get; set; }
        public string fechaInicio { get; set; }
        public string fechaFin { get; set; }
        public string fechaEmision { get; set; }
    }
}
