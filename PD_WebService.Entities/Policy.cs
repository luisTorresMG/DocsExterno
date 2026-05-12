using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class Policy
    {
        public string SCERTYPE { get; set; }
        public int NBRANCH { get; set; }

        public int NPRODUCT { get; set; }

        public Int64 NPOLICY { get; set; }

        public string SCLIENT { get; set; }

        public double NCAPITAL { get; set; }

        public double NPREMIUM { get; set; }

        public string DISSUEDAT { get; set; }

        public string DEXPIRDAT { get; set; }

        public Int64 NCERTIF { get; set; }

        public virtual Client CLIENT {get;set;}

        public virtual List<Client> ASEGURADOS { get; set; }

        public double prima { get; set; } ///SIRVE PARA POLIZA Y PARA CERTIFICADO EL CAMPO

        public double primaIGV { get; set; }//ES LA QUE SE SACA CON FORMULA EN SQL

        public string Tablaconfigurada { get; set; }
    }
}
