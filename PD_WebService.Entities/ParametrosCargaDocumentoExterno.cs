using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Entities
{
    public class ParametrosCargaDocumentoExterno
    { 
        public Int64 idPoliza { get; set; }
        public Int64 idCertificado { get; set; }
        public int firma { get; set; }
        public Double sumaasegurada { get; set; }
        public string nombrertf { get; set; }
        public string lote { get; set; }
        public List<Usuario> usuarios { get; set; }
        public List<Documento> documentos { get; set; }
        public int idTipoDocumento { get; set; }
        public int idProducto { get; set; }
        public int idDocumento { get; set; }
        public string rutaDirectorio { get; set; }
        public string rutadocumento { get; set; }
        public string nombrepdf { get; set; }
        public int iduser { get; set; }
        public Int32 aprobacion { get; set; }
        public string nombreArchivoEliminar { get; set; }
        public int idRamo { get; set; }
        public Double prima { get; set; }
        public string contratante { get; set; }
        public int idMoneda { get; set; }
        public int usuario { get; set; }
        public string codTipoDoc { get; set; }
        public string generaSaludo { get; set; }
        public int idTipoConsulta { get; set; }
        public int idTipoAccion { get; set; }
        
    }
}
