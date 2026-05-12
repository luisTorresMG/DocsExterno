using PD_WebService.Core;
using System;
using System.Collections.Generic;
using System.ServiceModel.Activation;
using Newtonsoft.Json;
using PD_WebService.Entities;
using System.IO;
using System.Reflection;
using log4net;
using log4net.Config;

namespace PD_WebService
{
    [AspNetCompatibilityRequirements(RequirementsMode = AspNetCompatibilityRequirementsMode.Allowed)]



    public class WsGenerarPDFexterno : IWsGenerarPDFexterno
    {
        private static readonly ILog _log = LogManager.GetLogger(MethodBase.GetCurrentMethod().DeclaringType);
        public System.Web.UI.ClientScriptManager ClientScript { get; }
        private CargaDocumentoExternoCore _CargaDocumentoExternoCore = new CargaDocumentoExternoCore();

        // Para usar HTTP GET, agregue el atributo [WebGet]. (El valor predeterminado de ResponseFormat es WebMessageFormat.Json)
        // Para crear una operación que devuelva XML,
        //     agregue [WebGet(ResponseFormat=WebMessageFormat.Xml)]
        //     e incluya la siguiente línea en el cuerpo de la operación:
        //         WebOperationContext.Current.OutgoingResponse.ContentType = "text/xml";


        public string CargaDocumentoExterno(string informacionDocumentos, string informacionUsuarios, string rutaDirectorio)
        {
            try
            {
                XmlConfigurator.Configure();
                ParametrosCargaDocumentoExterno datos = new ParametrosCargaDocumentoExterno();
                //rutaDirectorio = "C:\\Documentos WS externo";
                //ParallelEnumerable //compilar  local descomentar
                //informacionUsuarios = "[" +
                //    //  "{ 'Nombre':'omar','Apellido':'','Correo':'omar.figueroa@eisei.net.mx','DNI':'12345678', 'Documentos': [ { 'nombre':'documento1'},{ 'nombre':'documento2'} ]}, " +
                //    "{ 'Nombre':'Daniel','Apellido':'','Correo':paolo.rivera.rivera@gmail.com'}, " +
                //    //"{ 'Nombre':'Daniel','Apellido':'','Correo':'daniel.mercado@eisei.net.mx','DNI':'10158883', 'Documentos': [ { 'nombre':'documento3'} ]}, " +
                //    //  "{ 'Nombre':'Mario','Apellido':'','Correo':'mario.alcala@eisei.net.mx','DNI':'45678321', 'Documentos': [ { 'nombre':'documento5'} ]} " +
                //    "]";
                //informacionDocumentos = "[" +
                //    "{'Poliza':'4130','Certificado':'1000005966','NombrePlantilla': 'Certificado Caja Arequipa Pol 4130'}, " +
                //    //"{ 'Nombre':'Documento3','Poliza':'441','Certificado':'1','SumaAsegurada':'0', 'NombrePlantilla': 'Póliza Accidentes Personales','Ramo': '', 'Producto': '', 'Prima': '', 'DocContratante': '01020568444737'}, " +
                //    //"{ 'Nombre':'Documento2','Poliza':'91145','Certificado':'2','SumaAsegurada':'40000', 'NombrePlantilla': 'Póliza Accidentes Personales','Ramo': '61', 'Producto': '-2', 'Prima': '358', 'DocContratante': '01020568444737' ,'TipoAccion':'GenerarPDF','TipoConsulta':'Cliente'}, " +
                //    //"{ 'Nombre':'Documento4','Poliza':'81545','Certificado':'4','SumaAsegurada':'40000', 'NombrePlantilla': 'Póliza Accidentes Personales','Ramo': '61', 'Producto': '-2', 'Prima': '358', 'DocContratante': '01020568444737' ,'TipoAccion':'ImportarPDF','TipoConsulta':'Cliente'}, " +
                //    //"{ 'Nombre':'Documento5','Poliza':'441','Certificado':'5','SumaAsegurada':'40000', 'NombrePlantilla': 'Póliza Accidentes Personales','Ramo': '61', 'Producto': '-2', 'Prima': '358', 'DocContratante': '01020568444737' ,'TipoAccion':'ImportarPDF','TipoConsulta':'Cliente'} " +
                //    //
                //    "]";

                if (informacionDocumentos == "" || informacionDocumentos == null)
                {
                    _log.Error("La información del documento esta incompleta");
                    throw new Exception("La información del documento esta incompleta");
                }
                datos.documentos = JsonConvert.DeserializeObject<List<Documento>>(informacionDocumentos);


                //valido el nombre de la plantilla y al mismo tiempo obtengo el generarPDF y Tipoconsulta para obtener unos datos

                _CargaDocumentoExternoCore.validaPlantilla(datos);

                bool crearArchivoRTF_PDF = false;

                if (datos.documentos[0].IdTipoConsulta == 1)
                {
                    crearArchivoRTF_PDF = true;
                }
                if (datos.documentos[0].IdTipoConsulta == 0)
                {
                    crearArchivoRTF_PDF = false;
                }


                if (informacionUsuarios == "" || informacionUsuarios == null)
                {
                    _log.Error("La información de los usuarios esta incompleta");
                    throw new Exception("La información de los usuarios esta incompleta");
                }


                datos.usuarios = JsonConvert.DeserializeObject<List<Usuario>>(informacionUsuarios);

                if ((rutaDirectorio == null || rutaDirectorio == "") && !crearArchivoRTF_PDF)
                {
                    if(datos.documentos[0].IdTipoAccion == 0)
                    {
                        _log.Error("rutaDirectorio. " + rutaDirectorio);
                        _log.Error("Falta especificar el directorio.");
                        throw new Exception("Falta especificar el directorio.");
                    }
                }
                
                datos.rutaDirectorio = rutaDirectorio;
                _log.Info("datos.rutaDirectorio. " + datos.rutaDirectorio);

                _log.Info("informacionUsuarios " + informacionUsuarios);

                _log.Info("informacionDocumentos " + informacionDocumentos);

                
                if (!crearArchivoRTF_PDF)
                {
                    //si crearArchivoRTF_PDF es falso entonces es el flujo de importar el archivo pdf al servidor
                    _CargaDocumentoExternoCore.iniciarProceso(datos);
                }
                else if (datos.documentos[0].NombrePlantilla == "Certificado Caja Arequipa Pol 4130") //PR88
                {
                    _log.Info("Generación de PDF Genérico ");

                    datos.idPoliza = Convert.ToInt32(datos.documentos[0].Poliza);
                    datos.idCertificado = Convert.ToInt64(datos.documentos[0].Certificado);
                    datos.generaSaludo = datos.documentos[0].GeneraSaludo;
                    _CargaDocumentoExternoCore.GeneradorCertificadoTablaIntermedia(datos);

                }/*
                else if (datos.documentos[0].NombrePlantilla == "Solicitud Certificado SABSA") //PR88
                {
                    _log.Info("Generación de PDF Genérico ");

                    datos.idPoliza = Convert.ToInt32(datos.documentos[0].Poliza);
                    datos.idCertificado = Convert.ToInt64(datos.documentos[0].Certificado);
                    datos.generaSaludo = datos.documentos[0].GeneraSaludo;
                    _CargaDocumentoExternoCore.GeneradorCertificadoTablaIntermedia(datos);

                }*/
                else if (datos.documentos[0].IdTipoConsulta == 1)
                {
                    //si crearArchivoRTF_PDF es true entonces es el flujo de remplazar las secciones en el rtf y crear el pdf
                    datos.idPoliza = Convert.ToInt32(datos.documentos[0].Poliza);
                    datos.idCertificado = Convert.ToInt64(datos.documentos[0].Certificado);
                    datos.generaSaludo = datos.documentos[0].GeneraSaludo;

                    _CargaDocumentoExternoCore.GeneradorCertificadoTablaCliente(datos);
                }
                else if (datos.documentos[0].IdTipoConsulta == 0)
                {
                    datos.idPoliza = Convert.ToInt32(datos.documentos[0].Poliza);
                    datos.idCertificado = Convert.ToInt64(datos.documentos[0].Certificado);
                    datos.generaSaludo = datos.documentos[0].GeneraSaludo;

                    _CargaDocumentoExternoCore.GeneradorCertificadoTablaIntermedia(datos);
                }

                return JsonConvert.SerializeObject(new JsonRespuesta()
                {
                    Estatus = "OK",
                    Error = ""
                });
            }

            catch (Exception e)
            {
                _log.Info(" ********** ERROR no se creo poliza1 ************ " + e.Message);

                return JsonConvert.SerializeObject(new JsonRespuesta()
                {
                    Estatus = "ERROR",
                    Error = e.Message

                });
            }
            finally
            {
                _CargaDocumentoExternoCore = null;
                GC.Collect();
            }
        }

    }
}
