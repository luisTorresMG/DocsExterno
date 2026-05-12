using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class DocumentoFirmaCSV
    {
        public string Nombre { get; set; }
        public string Password { get; set; }
        public string DocumentoIdentidad { get; set; }
        public string Correo { get; set; }
        public string IdentificadorConsultas { get; set; }
    }
}
