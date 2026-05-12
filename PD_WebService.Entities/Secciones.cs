using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Secciones
    {
        public int idSeccion { get; set; }
        public string nombreSeccion { get; set; }
        public string contenido { get; set; }
        public int idDocumento { get; set; }
    }
}
