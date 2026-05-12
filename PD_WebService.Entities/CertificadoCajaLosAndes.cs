using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class CertificadoCajaLosAndes
    {
        public Int64 NumeroPoliza { get; set; }
        public Int64 Certificado { get; set; }
        public DateTime FechaEmision { get; set; }
        public string NombreAsegurado { get; set; }
        public string DireccionAsegurado { get; set; }
        public string SClientAsegurado { get; set; }
        public string DocumentoAsegurado { get; set; }
        public string NombreBeneficiario1 { get; set; }
        public string NombreBeneficiario2 { get; set; }
        public string DireccionBeneficiario1 { get; set; }
        public string DireccionBeneficiario2 { get; set; }
        public string RelacionBeneficiario1 { get; set; }
        public string RelacionBeneficiario2 { get; set; }
        public string PorcentajeBeneficiario1 { get; set; }
        public string PorcentajeBeneficiario2 { get; set; }
        public string PlanCertificado { get; set; }
    }
}
