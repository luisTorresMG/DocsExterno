using PD_WebService.Entities;
using System;
using System.Collections.Generic;
using System.Linq;
using System.ServiceModel;
using System.Text;
using System.Threading.Tasks;
using System.Web.Mvc;

namespace PD_WebService
{
    [ServiceContract]
    public interface IWsGenerarPDFexterno
    {
        /// <summary>
        /// Se ingresan los datos de las polizas guardadas en el sistema viejo de Protecta al web service para guardarlos en el nuevo sistema de póliza digital.
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="aprobacion"></param>
        /// <param name="firma"></param>
        /// <param name="lote"></param>
        /// <returns></returns>
        [OperationContract]
        string CargaDocumentoExterno(string informacionDocumentos, string informacionUsuarios, string rutaDirectorio);
    }
}
