using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class CertificadoCampoFe
    {
        public Int64 NumeroPoliza { get; set; }
        public Int64  Certificado { get; set; }
        public DateTime FechaEmision { get; set; }
        public DateTime FechaVigencia { get; set; }
        public DateTime FechaFinVigencia { get; set; }
        public string NombreAsegurado { get; set; }
        public string DocumentoAsegurado { get; set; }
        public string TelefonoAsegurado { get; set; }
        public string EmailAsegurado { get; set; }
        public string SexoAsegurado { get; set; }
        public DateTime FechaNacimientoAsegurado { get; set; }
        public int EdadAsegurado { get; set; }
        public string DireccionAsegurado { get; set; }
        public string NombreBeneficiario { get; set; }
        public string DocumentoBeneficiario { get; set; }
        public string RelacionBeneficiario { get; set; }
        public string TipoDocAsegurado { get; set; }
        public string TipoDocBeneficiario { get; set; }
        public string SClientAsegurado { get; set; }
        public string SClientBeneficiario { get; set; }
        public int NModulec { get; set; }
    }
}
