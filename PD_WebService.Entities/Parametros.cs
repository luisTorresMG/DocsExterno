using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Parametros
    {
        public int idParametro{ get; set; }
        public string clave { get; set; }
        public string parametro { get; set; }
        public string descripcion { get; set; }
        public int estado { get; set; }
    }
}
