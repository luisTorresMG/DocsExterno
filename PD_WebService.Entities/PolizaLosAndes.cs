using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class PolizaLosAndes
    {
        public Int64 Npolicy { get; set; }
        public Int64 Ncertif { get; set; }
        public string Siddoc { get; set; }

        public double NCAPITAL { get; set; }

        public double NPREMIUM { get; set; }

        public string NRole { get; set; }
        public string FechaEmision { get; set; }

        public string Direccion { get; set; }

    }
}
