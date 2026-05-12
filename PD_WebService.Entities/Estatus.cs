using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Estatus
    {
        public int idNivel { get; set; }
        public string nivel { get; set; }
        public int numFuncionarios { get; set; }
        public int operacion { get; set; }
        public int orden { get; set; }
    }
}
