using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Asegurado
    {
        public string DNI { get; set; }
        public string apPaterno { get; set; }
        public string apMaterno { get; set; }
        public string Nombre { get; set; }
        public string FechaNac { get; set; }
        public string InfoDetallda { get; set; }
        public string numero { get; set; }
    }
}
