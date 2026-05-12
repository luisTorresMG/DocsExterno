using iTextSharp.text.pdf;
using log4net;
using log4net.Config;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using PD.Repository;
using PD_WebService.DataAccess;
using PD_WebService.Entities;
using PD_WebService.Util;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Text;
using System.Text.RegularExpressions;

namespace PD_WebService.Core
{
    public class CargaDocumentoExternoCore
    {
        #region Variables
        CorreoCore _CorreoLogic { get; set; }

        public const int _Asignada = 1;
        public const int _Emitida = 1;
        bool ConstanciaAsegurados = true;
        CargaDocumentoExternoDataAccess _DocumentosAccess;
        ParametrosDataAccess _ParametrosDataAccess;
        private string Pendientes { get; set; }

        private string PendientesRTF { get; set; }

        private string Prioridad { get; set; }

        private string Completado { get; set; }

        private string Docs { get; set; }

        private string NoEnviados { get; set; }

        private string Archivo { get; set; }
        private string ArchivoSinRuta { get; set; }
        private string ArchivoRtf { get; set; }
        private string ArchivoAUX { get; set; }

        public Boolean bandera = true;

        private string CorreoAviso { get; set; }

        private static readonly ILog _log = LogManager.GetLogger(MethodBase.GetCurrentMethod().DeclaringType);

        #endregion

        #region Constructor
        public CargaDocumentoExternoCore()
        {
            _CorreoLogic = new CorreoCore();
            _DocumentosAccess = new CargaDocumentoExternoDataAccess();
            _ParametrosDataAccess = new ParametrosDataAccess();
        }
        #endregion

        #region Reutilizables
        void CreacionCarpetas()
        {
            Pendientes = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_APR).parametro;

            PendientesRTF = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_PENRTF).parametro;

            Prioridad = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_PRIORIDAD).parametro;

            Completado = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_COM).parametro;

            Docs = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_DOC).parametro;

            NoEnviados = _ParametrosDataAccess.GetParameterByClave(Params.RUTA_NOE).parametro;



            if (!Directory.Exists(Docs))
            {
                try
                {
                    Directory.CreateDirectory(Docs);
                }
                catch (Exception e)
                {

                    throw new Exception(e.Message + ":" + e.StackTrace);
                }
            }

            if (!Directory.Exists(Pendientes))
            {
                try
                {
                    Directory.CreateDirectory(Pendientes);
                }
                catch (Exception e)
                {
                    throw new Exception(e.Message + ":" + e.StackTrace);
                }
            }

            if (!Directory.Exists(Prioridad))
            {
                try
                {
                    Directory.CreateDirectory(Prioridad);
                }
                catch (Exception e)
                {
                    throw new Exception(e.Message + ":" + e.StackTrace);
                }
            }

            if (!Directory.Exists(Completado))
            {
                try
                {
                    Directory.CreateDirectory(Completado);
                }
                catch (Exception e)
                {
                    throw new Exception(e.Message + ":" + e.StackTrace);
                }
            }

        }
        #endregion

        #region Metodos
        public int getNuevoLote()
        {
            return _DocumentosAccess.getNuevoLote();
        }
        public void iniciarProceso(ParametrosCargaDocumentoExterno datos)
        {
            try
            {
                XmlConfigurator.Configure();
                CreacionCarpetas();
                NetworkConnectionManager manager = NetworkConnectionManager.Instance;
                using (IDisposable conn = manager.Connect(@"\\Prtsrvnasapp\PRD", obtainConfig("usrNAS"), obtainConfig("pwdNAS")))//"usr_srv_pdprd", "n8MoSti#hu"))
                {
                    if (!Directory.Exists(datos.rutaDirectorio))
                    {
                        _log.Error("entro al if (!Directory.Exists(rutaDirectorio)), la ruta que no existe es  " + datos.rutaDirectorio);
                        _log.Error("La ruta del directorio no existe.");
                        throw new Exception("La ruta del directorio no existe.");
                    }

                    List<string> correos = new List<string>();
                    _log.Info("Ruta documento: " + datos.rutaDirectorio);
                    DirectoryInfo directory = new DirectoryInfo(datos.rutaDirectorio);
                    bool pesoBandera = true;
                    _log.Info("valida datos del json.");
                    // validaDatosNull datos del json
                    validaDatosNull(datos);
                    _log.Info("se obtiene el lote.");
                    datos.lote = Convert.ToString(getNuevoLote());

                    //Ciclo para añadir los archivos a base de datos y extraer la información
                    foreach (var archivo in directory.GetFiles("*", SearchOption.AllDirectories))
                    {
                        var ejecutarProceso = false;
                        var cliente = "";
                        var correoCli = "";

                        //Se enviaran los correos

                        _log.Info("Verificara los documentos.");

                        #region documentos rechazados
                        foreach (var us in datos.usuarios)
                        {
                            foreach (var doc in us.Documentos)
                            {
                                _log.Info("documentos - doc: " + (doc.nombre.Trim() + ".pdf").ToUpper());
                                _log.Info("Directory - doc: " + archivo.Name.ToUpper());

                                if ((doc.nombre.Trim().Replace(".pdf", "") + ".pdf").ToUpper() == archivo.Name.ToUpper())
                                {
                                    _log.Info("Se validará el peso del documento: " + archivo.FullName);
                                    FileInfo fileInfo = new FileInfo(archivo.FullName);
                                    long fileSize = fileInfo.Length;
                                    double fileSezeMb = fileSize / 1024.0d / 1024.0d;

                                    _log.Info(fileSize + " b, " + fileSezeMb + " mb");
                                    if (fileSezeMb > 30.0d)
                                    {
                                        DateTime now = DateTime.Now;
                                        string rutaRechazo = string.Format("{0}\\{1}\\", NoEnviados, now.ToString("dd-MM-yyyy"));
                                        _log.Info("El documento pesa mas de 30 mb, no se enviará");
                                        if (!Directory.Exists(rutaRechazo))
                                        {
                                            _log.Info("Se creará la ruta " + rutaRechazo);
                                            Directory.CreateDirectory(rutaRechazo);
                                        }
                                        _log.Info(string.Format("El documento {0} se moverá a la ruta {1}", archivo.Name, rutaRechazo));
                                        File.Copy(archivo.FullName, rutaRechazo + archivo.Name, true);
                                        _log.Info("Se registrará el documento en BD");
                                        _log.Info("IdPoliza: " + datos.idPoliza + " Certificado: " + datos.idCertificado);
                                        _DocumentosAccess.RegistrarDocumentoRechazado(archivo.Name, string.Format("{0}\\{1}", NoEnviados, archivo.Name), Convert.ToInt64(datos.documentos[0].Poliza), Convert.ToInt64(datos.documentos[0].Certificado), datos.documentos[0].NombrePlantilla);
                                        _log.Info("Se registró correctamente");
                                        pesoBandera = false;
                                        goto final;
                                    }
                                    _log.Info("Si se procesara el documento " + archivo.Name.ToUpper());
                                    doc.existe = 1;
                                    cliente = us.Nombre.Trim() + " " + us.Apellido.Trim();
                                    correoCli = us.Correo.Trim();
                                    ejecutarProceso = true; //Con uno que lo tenga asignado se podra ejecutar el proceso.
                                }
                            }
                        }
                        #endregion

                        _log.Info("Bandera peso documento: " + pesoBandera);

                        if (ejecutarProceso && pesoBandera)
                        {
                            _log.Info("Se ejecutara proceso.");

                            var bandListo = false;

                            foreach (var doc in datos.documentos)
                            {
                                if ((doc.Nombre.Trim() + ".pdf").ToUpper() == archivo.Name.ToUpper())
                                {
                                    if (doc.Ramo == null)
                                    {
                                        doc.Ramo = "";
                                    }
                                    if (doc.Producto == null)
                                    {
                                        doc.Producto = "";
                                    }
                                    if (doc.DocContratante == null)
                                    {
                                        doc.DocContratante = "";
                                    }
                                    if (doc.Prima == null)
                                    {
                                        doc.Prima = "";
                                    }
                                    if (doc.SumaAsegurada == null || doc.SumaAsegurada == "")
                                    {
                                        doc.SumaAsegurada = "0";
                                    }
                                    if (doc.GeneraSaludo == null || doc.GeneraSaludo.Equals(""))
                                    {
                                        doc.GeneraSaludo = "N";
                                    }

                                    if (doc.Poliza != "") { datos.idPoliza = Convert.ToInt64(doc.Poliza); }
                                    if (doc.Certificado != "") { datos.idCertificado = Convert.ToInt32(doc.Certificado.Trim()); }
                                    if (doc.SumaAsegurada != "") { datos.sumaasegurada = Convert.ToDouble(doc.SumaAsegurada.Trim()); }
                                    datos.nombrertf = doc.NombrePlantilla.Trim() + ".rtf";
                                    datos.rutadocumento = datos.rutaDirectorio + "\\" + archivo.Name;
                                    datos.nombrepdf = datos.lote + "_" + archivo.Name;
                                    if (doc.Ramo.Trim() != "") { datos.idRamo = Convert.ToInt32(doc.Ramo.Trim()); } else { datos.idRamo = -1; }
                                    if (doc.Producto.Trim() != "") { datos.idProducto = Convert.ToInt32(doc.Producto.Trim()); } else { datos.idProducto = -1; }
                                    if (doc.Prima != "") { datos.prima = Convert.ToDouble(doc.Prima); } else { datos.prima = -1; }
                                    if (doc.DocContratante.Trim() != "") { datos.contratante = doc.DocContratante.Trim(); } else { datos.contratante = "-1"; }
                                    if (doc.GeneraSaludo != "") { datos.generaSaludo = doc.GeneraSaludo; }
                                    bandListo = true;
                                    break;

                                }
                            }
                            if (bandListo && pesoBandera)
                            {
                                _log.Info("inicia GeneradorCertificado.");

                                List<string> correosAenviar = new List<string>();

                                correosAenviar = GeneradorCertificado(datos, cliente, correoCli);


                                var agregarCorreo = true;
                                foreach (var newCorreo in correosAenviar)
                                {
                                    if (correos.Count == 0)
                                    {
                                        _log.Info("correos " + newCorreo);
                                        correos.Add(newCorreo);
                                    }
                                    else
                                    {
                                        foreach (var oldCorreo in correos)
                                        {
                                            _log.Info("correos " + newCorreo);
                                            if (oldCorreo == newCorreo)
                                            {
                                                agregarCorreo = false;
                                                break;
                                            }
                                        }
                                        if (agregarCorreo) correos.Add(newCorreo);
                                    }
                                }
                            }
                        }
                    }
                    _log.Info("termina for de documentos.");
                    if (pesoBandera)
                    {
                        _log.Info("Se insertaran los usuarios.");
                        foreach (var us in datos.usuarios)
                        {
                            string documentos = "";

                            foreach (var doc in us.Documentos)
                            {
                                if (doc.existe == 1) documentos += (datos.lote + "_" + doc.nombre.Trim() + ".pdf" + ";"); //Si nunca cambio a 1, entonces nunca existio en el directorio.
                            }


                            if (datos.generaSaludo.Trim().ToUpper().Equals("S"))
                            {
                                _log.Info("Consulta destinatario");

                                Client destinatario = _DocumentosAccess.GetDataDestinatario(us.DNI);

                                if (destinatario == null)
                                {
                                    _log.Info("Validación  No se encuentra el destinatario. " + us.DNI);
                                    throw new Exception("Validación  No se encuentra el destinatario con DNI. " + us.DNI);
                                }

                                if (destinatario.SSEXCLIEN.Equals("Hombre"))
                                {
                                    string nombrePersonalizado = "Estimado Sr. " + us.Nombre;
                                    us.Nombre = nombrePersonalizado;
                                }
                                if (destinatario.SSEXCLIEN.Equals("Mujer"))
                                {
                                    string nombrePersonalizado = "Estimada Sra. " + us.Nombre;
                                    us.Nombre = nombrePersonalizado;
                                }
                            }


                            _log.Info("Se inserta la informacion en la tabla de usuarios externos");

                            _DocumentosAccess.insertUsuarios(datos.lote, us, documentos);
                        }
                        _log.Info("Se enviaran los correos");

                        #region Envio de correos
                        foreach (var c in correos)
                        {
                            _log.Info("destinatario " + c);
                            _CorreoLogic.Enviar(c, null, "", "Tienes el lote '" + datos.lote + "' de pólizas en espera de aprobación.");
                        }
                        #endregion
                    }
                }

            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);
            }

        final:
            _log.Info("Final método IniciarProceso");
        }

        public static string obtainConfig(string value)
        {
            try
            {
                ExeConfigurationFileMap customConfigFileMap = new ExeConfigurationFileMap();
                customConfigFileMap.ExeConfigFilename = AppDomain.CurrentDomain.BaseDirectory + "appConfig.xml";
                Configuration customConfig = ConfigurationManager.OpenMappedExeConfiguration(customConfigFileMap, ConfigurationUserLevel.None);
                AppSettingsSection appSettings = (customConfig.GetSection("appSettings") as AppSettingsSection);
                return appSettings.Settings[value].Value;
            }
            catch (Exception ex)
            {
                return ex.Message.ToString();
            }
        }

        public List<string> GeneradorCertificado(ParametrosCargaDocumentoExterno datos, string cliente, string correoCli)
        {
            List<string> correosAenviar = new List<string>();
            try
            {
                #region valida Plantillas
                ParametrosCargaDocumentoExterno datosPlantilla = _DocumentosAccess.GetDatosDoc(datos.nombrertf);

                if (datosPlantilla == null)
                {
                    throw new Exception("No se encontró ninguna plantilla con el nombre '" + datos.nombrertf + "'.");
                }
                #endregion

                if (datos.generaSaludo.Trim().ToUpper().Equals("S"))
                {
                    _log.Info("Consulta destinatario");

                    foreach (var us in datos.usuarios)
                    {
                        _log.Info("Consulta destinatario");

                        Client destinatario = _DocumentosAccess.GetDataDestinatario(us.DNI);

                        if (destinatario == null)
                        {
                            _log.Info("Validación  No se encuentra el destinatario. " + us.DNI);
                            throw new Exception("Validación  No se encuentra el destinatario con DNI. " + us.DNI);
                        }
                    }
                }


                #region flujo normal obtiene todos los datos de la poliza de la  base de datos              
                _log.Info("flujo normal obtiene todos los datos de la poliza de la  base de datos ");
                if (datos.idRamo == -1 & datos.idProducto == -1 & datos.prima == -1)
                {
                    _log.Info("Obtengo los datos de la poliza");

                    Policy poliza = _DocumentosAccess.GetPoliza(datos.idPoliza);

                    if (poliza == null)
                    {
                        throw new Exception("No se encontró la póliza.");
                    }
                    else
                    {

                        if (datos.generaSaludo.Trim().ToUpper().Equals("S"))
                        {
                            if (!datos.contratante.Equals(""))
                            {
                                poliza.SCLIENT = datos.contratante;
                            }
                            else
                            {
                                throw new Exception("Favor de ingresar el contratante.");
                            }

                        }

                        if (datosPlantilla.idProducto != -2) //Todos los productos
                        {
                            var bandProd = false;
                            //productos por ramo
                            _log.Info("Algun producto del ramo");

                            var productos = _DocumentosAccess.getProductos(datosPlantilla.idDocumento);

                            if (productos == null)
                            {
                                throw new Exception("No se encontró el Producto de la Póliza.");
                            }

                            foreach (var producto in productos)
                            {
                                if (poliza.NPRODUCT == producto.NPRODUCT)
                                {
                                    bandProd = true;
                                    break;
                                }
                            }
                            if (!bandProd)
                            {
                                throw new Exception("El producto de la póliza no coincide con el producto del documento.");
                            }
                        }
                        else
                        {
                            _log.Info("Todos los productos del ramo");
                            var ramo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                        }
                    }
                    _log.Info("Obtengo los datos del certificado");
                    Policy certificado = _DocumentosAccess.GetCertificado(poliza.NPOLICY, datos.idCertificado);
                    _log.Info("pOLIZA ." + poliza.NPOLICY + "CERTIFICADO " + datos.idCertificado);
                    if (certificado == null)
                    {
                        _log.Info("Validación No se encuentra el certificado.");
                        throw new Exception("No se encontró el certificado.");
                    }

                    _log.Info("Obtengo los datos del cliente");

                    Client clientes = _DocumentosAccess.GetDataClient(poliza.SCLIENT);

                    if (clientes == null)
                    {
                        _log.Info("Validación  No se encuentra el contratante. " + poliza.SCLIENT);
                        throw new Exception("Validación  No se encuentra el contratante. " + poliza.SCLIENT);
                    }

                    poliza.SCLIENT = clientes.SCient;
                    _log.Info("Obtengo los datos de la direccion del contratante");
                    List<Address> direccionesC = _DocumentosAccess.GetAddress(poliza.SCLIENT);

                    //contador de asegurados por poliza
                    // si es mayor a 1 no entrara  a el proceso que optiene los datos de asegurdo
                    _log.Info("Obtengo los datos de rolesAsegurado");
                    rolesUsuario rolesAsegurado = _DocumentosAccess.GetRoles(poliza.NPOLICY, datos.idCertificado);

                    if (rolesAsegurado == null)
                    {
                        _log.Info("no se encuentra el rol del Asegurado.");
                        throw new Exception("No se encontró el rol del Asegurado.");
                    }

                    _log.Info("Obtengo los datos del asegurado");
                    //se obtiene el asegurado de roles asi lo pide paolo se cambia de certificado.SCLIENT a  rolesAsegurado.SCLIENT
                    Client asegurado = _DocumentosAccess.GetDataClient(rolesAsegurado.SCLIENT);

                    if (asegurado == null)
                    {
                        _log.Info("No se encuentra el Asegurado.");
                        throw new Exception("No se encontró el  Asegurado.");
                    }


                    ////se obtiene el asegurado de roles asi lo pide paolo se cambia de certificado.SCLIENT a  rolesAsegurado.SCLIENT
                    _log.Info("Obtengo lla direccion del asegurado");
                    List<Address> direccionesAseg = _DocumentosAccess.GetAddress(rolesAsegurado.SCLIENT);
                    _log.Info("Obtengo la moneda");
                    Moneda moneda = _DocumentosAccess.GetMoneda(poliza.NPOLICY, certificado.NCERTIF);

                    if (moneda == null)
                    {
                        throw new Exception("No se encontró la moneda.");
                    }
                    _log.Info("Obtengo los correos del revisor de la poliza");
                    List<Correos> correos = _DocumentosAccess.SP_CORREOSREVISOR(poliza.NCAPITAL, moneda.NCODIGINT);

                    if (correos.Count == 0)
                    {
                        _log.Info("Validación  La regla está incompleta.");
                        throw new Exception("La regla de aprobación está incompleta, favor de verificarla.");
                    }

                    _log.Info("Obtengo la regla de aprobacion");
                    reglaAprobacion reglaApro = _DocumentosAccess.GetRegla(poliza.NCAPITAL, moneda.NCODIGINT);

                    if (reglaApro == null)
                    {
                        _log.Info("No se encontró la regla de Aprobacion para el Documento " + datos.nombrertf + ", favor de verificar que exista una regla para la moneda " + moneda.SDESCRIPT + " y la suma Aseguradad " + poliza.NCAPITAL);

                        throw new Exception("No se encontró la regla de Aprobacion para el Documento " + datos.nombrertf + ", favor de verificar que exista una regla para la moneda " + moneda.SDESCRIPT + " y la suma Aseguradad " + poliza.NCAPITAL);
                    }

                    _log.Info("Obtengo las primasvigencia");

                    life primasVigencia = _DocumentosAccess.GetPrimas(poliza.NPOLICY, datos.idCertificado);

                    if (primasVigencia == null)
                    {
                        throw new Exception("No se encontró la prima  de la póliza en la tabla life, favor de intentar con otro certificado.");
                    }
                    _log.Info("Validación  No se encuentra el Asegurado.");

                    _log.Info("Obtengo el usuario ADMINPD creador de la poliza");

                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");

                    if (iduser == null)
                    {
                        _log.Info("Validación  No se encuentra el usuario Externo.");
                        throw new Exception("No se encontró el usuario EXTERNO.");
                    }




                    _log.Info(" Se carga la póliza");
                    var pd_poliza = _DocumentosAccess.SetPoliza(datos.idPoliza, datosPlantilla.firma, poliza.NBRANCH, poliza.NCAPITAL, poliza.NPRODUCT,
                                                                DateTime.Parse(primasVigencia.DSTARTDATE), clientes.SClieName, asegurado.SClieName,
                                                                datos.lote, datosPlantilla.idTipoDocumento, reglaApro.idRegla, datosPlantilla.idDocumento,
                                                                certificado != null ? certificado.NCERTIF : 0, datos.generaSaludo);

                    _log.Info("termina insert a pd_polizas");

                    _log.Info("update poliza");

                    var pd_actuliza = _DocumentosAccess.Update(
                        clientes != null ? clientes.SCient : "-",
                        certificado != null ? certificado.prima : 0,
                        primasVigencia.DSTARTDATE != "-" ? primasVigencia.DSTARTDATE : null,
                        primasVigencia.DEXPIRDAT != "-" ? primasVigencia.DEXPIRDAT : null,
                        moneda != null ? moneda.SSHORT_DES : "-",
                        asegurado.SCUIT != null ? asegurado.SCUIT : "-",
                        direccionesAseg.Count >= 1 ? direccionesAseg[0].SSTREET : "-",
                        cliente,
                        asegurado != null ? asegurado.SSEXCLIEN : "-",
                        correoCli,
                         "-",
                        asegurado.DBIRTHDAT != "-" ? asegurado.DBIRTHDAT : null,
                        direccionesAseg.Count >= 1 ? direccionesAseg[0].SSTREET1 : "-",
                        primasVigencia != null ? primasVigencia.prima : 0,
                        certificado.DISSUEDAT != "-" ? certificado.DISSUEDAT : null,
                        certificado.DEXPIRDAT != "-" ? certificado.DEXPIRDAT : null,
                        datosPlantilla.idTipoDocumento,
                        pd_poliza.IDGENERICO,
                        moneda.NCODIGINT);

                    _log.Info("termina update a pd_polizas");

                    Archivo = Pendientes + "\\" + datos.nombrepdf;
                    if (File.Exists(Archivo)) File.Delete(Archivo);
                    File.Copy(datos.rutadocumento, Archivo);

                    _log.Info("obtengo clave para cifrar pdf " + _DocumentosAccess.clavePDF(poliza.SCLIENT.ToString()).ClavePDF);

                    #region  Cifrado de PDF

                    string clavePDF = "";

                    clavePDF = _DocumentosAccess.clavePDF(poliza.SCLIENT.ToString()).ClavePDF;

                    if (clavePDF.Equals(""))
                    {
                        throw new Exception("No se obtuvo la clave para encriptar el archivo PDF");

                    }
                    _log.Info("clavePDF " + clavePDF + " clavePDF.Length " + clavePDF.Length);
                    if (clavePDF.Length > 12)
                    {
                        if (clavePDF.StartsWith("020")) //PR88
                        {
                            clavePDF.Substring(6, 8);
                        }
                        else if (clavePDF.StartsWith("010")) //PR88
                        {
                            clavePDF.Substring(3, 11);
                        }

                    }
                    //PARA GUARDAR LA CLAVE PDF EN LA TABLA ENVIOS EXTERNOS
                    if (!clavePDF.Equals(""))
                    {
                        foreach (var us in datos.usuarios)
                        {
                            us.DNI = clavePDF;
                        }
                    }

                    #endregion


                    _log.Info("incia validacion de a que usuario se asigna la poliza");

                    if (datosPlantilla.aprobacion == 1 & datosPlantilla.firma == 0 || datosPlantilla.aprobacion == 1 & datosPlantilla.firma == 1 || datos.documentos[0].NombrePlantilla == "Solicitud Certificado Clausulas Campo Fe" || datos.documentos[0].NombrePlantilla == "Solicitud Certificado - Sepultura")
                    {
                        _log.Info("se asigna la poliza al usuario establecido en la regla por que si lleva aprobacion");
                        foreach (var c in correos)
                        {

                            _log.Info("inserta a aprobacion");
                            var aprob = _DocumentosAccess.SetAprobacion(datos.idPoliza, c.IDUSUARIO, Util.Estatus.PENDIENTE, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                            _log.Info("inserta a Bitacora");
                            _DocumentosAccess.SetBitacora(datos.idPoliza, Pendientes, Util.Estatus.PENDIENTE, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, c.IDUSUARIO);


                            CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                            if (c.SE_MAIL != "" && c.SE_MAIL != null)
                            {
                                correosAenviar.Add(c.SE_MAIL.Trim());
                                _log.Info("Enviar correo. " + c.SE_MAIL.Trim());
                            }
                        }
                    }


                    else if (datosPlantilla.aprobacion == 0 & datosPlantilla.firma == 1)
                    { /// Lleva firma digital 
                      //0 - Si no pasara por el flujo de aprobacion  
                        _log.Info("sin aprobacion pero con firma");

                        var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                        _log.Info("inserta a Bitacora");
                        _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);


                        CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                        _log.Info("mueve el archivo a Prioridad");
                        _log.Info("Ruta origen: " + Archivo);
                        _log.Info("Ruta destino: " + Prioridad + "/" + datos.nombrepdf);
                        File.Move(Archivo, Prioridad + "/" + datos.nombrepdf);
                        _log.Info("Se movió el archivo PDF correctamente");
                    }
                    /// NO Lleva firma digital
                    else if (datosPlantilla.aprobacion == 0 & datosPlantilla.firma == 0)
                    {
                        _log.Info("sin aprobacion y sin  firma");
                        _log.Info("inserta en aporbacion ");
                        var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                        _log.Info("inserta a Bitacora ");
                        _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                        CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                        _log.Info("mueve el archivo a Prioridades");
                        File.Move(Archivo, Prioridad + "/" + datos.nombrepdf);
                    }
                }
                #endregion

                #region poliza no existe en bd

                // cuando no existe la poliza en la bd ingresa ramo, producto,prima, contratante
                else

                {
                    _log.Info("poliza no existe en bd");
                    validaDatosSiPolizaNoExiste(datos);

                    DateTime fecha = DateTime.Now;
                    string fechaActual = fecha.ToString("dd/MM/yyyy");

                    if (datosPlantilla.idProducto != -2) //Todos los productos
                    {
                        var bandProd = false;
                        //productos por ramo
                        _log.Info("Obtiene el producto ");

                        var productos = _DocumentosAccess.getProductos(datosPlantilla.idDocumento);

                        if (productos == null)
                        {
                            throw new Exception("No se encontró el Producto de la Póliza.");
                        }

                        foreach (var producto in productos)
                        {
                            if (datos.idProducto == producto.NPRODUCT)
                            {
                                bandProd = true;
                                break;
                            }
                        }
                        if (!bandProd)
                        {
                            throw new Exception("El producto de la póliza no coincide con el producto del documento.");
                        }
                    }
                    else
                    {
                        _log.Info("Todos los productos del ramo");

                        var ramo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;

                        if (datos.idRamo != ramo)
                        {
                            throw new Exception("El ramo de la póliza no coincide con el ramo del documento.");
                        }
                    }

                    _log.Info("obtiene le usuario creador de la póliza");

                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");

                    if (iduser == null)
                    {
                        throw new Exception("No se encontró el usuario EXTERNO.");
                    }
                    _log.Info("obtiene los correos revisor ");
                    List<Correos> correos = _DocumentosAccess.SP_CORREOSREVISOR(datos.sumaasegurada, datosPlantilla.idMoneda);

                    if (correos.Count == 0)
                    {
                        _log.Info("Validación  La regla está incompleta.");
                        throw new Exception("La regla esta incompleta, favor de verificarla.");
                    }

                    _log.Info("obtiene la regla de aprobacion");
                    reglaAprobacion reglaApro = _DocumentosAccess.GetRegla(datos.sumaasegurada, datosPlantilla.idMoneda);

                    if (reglaApro == null)
                    {
                        _log.Info("Validación  No se encuentra la regla de Aprobación.");

                        throw new Exception("No se encontró la regla de Aprobacion para el Documento " + datos.nombrertf + ", favor de verificar que exista una regla para la moneda " + datosPlantilla.idMoneda + " y la suma Aseguradad ");
                    }


                    _log.Info("Datos de entrada:");
                    _log.Info("Contratante: " + datos.contratante);
                    _log.Info("Inicia método GetDataClient");
                    Client clientes = _DocumentosAccess.GetDataClient(datos.contratante);

                    if (clientes == null)
                    {
                        _log.Info("Validación  No se encuentra el contratante. " + datos.contratante);

                        throw new Exception("Validación  No se encuentra el contratante.");
                    }

                    _log.Info("Termina método getDataClient");
                    _log.Info("Datos de salida:");
                    _log.Info(JsonConvert.SerializeObject(clientes, Formatting.Indented));


                    _log.Info("Inicia método SetPolizas");
                    _log.Info("Datos de entrada:");
                    _log.Info(JsonConvert.SerializeObject(datos, Formatting.Indented));
                    var pd_poliza = _DocumentosAccess.SetPoliza(datos.idPoliza, datosPlantilla.firma, datos.idRamo, datos.sumaasegurada, datos.idProducto,
                                                                DateTime.Parse(fechaActual), clientes.SClieName, datos.usuarios[0].Nombre.Trim() + " " + datos.usuarios[0].Apellido.Trim(),
                                                                datos.lote, datosPlantilla.idTipoDocumento, reglaApro.idRegla, datosPlantilla.idDocumento,
                                                                datos.idCertificado != 0 ? datos.idCertificado : 0, datos.generaSaludo);
                    _log.Info("Termina método SetPolizas");
                    _log.Info("Datos de salida:");
                    _log.Info(JsonConvert.SerializeObject(pd_poliza, Formatting.Indented));
                    _log.Info("Termina insert a pd_polizas");
                    _log.Info("update a pd_polizas");
                    var pd_actuliza = _DocumentosAccess.Update(
                          clientes != null ? clientes.SCient : "-",
                        0,
                        fechaActual,
                        fechaActual,
                        "-",
                        "-",
                        "-",
                        cliente,
                        "-",
                        correoCli,
                        "-",
                        fechaActual,
                        "-",
                        0,
                        fechaActual,
                        fechaActual,
                        datosPlantilla.idTipoDocumento,
                        pd_poliza.IDGENERICO,
                        datosPlantilla.idMoneda);

                    _log.Info("Termina update a pd_polizas");

                    Archivo = Pendientes + "\\" + datos.nombrepdf;
                    if (File.Exists(Archivo)) File.Delete(Archivo);
                    File.Copy(datos.rutadocumento, Archivo);

                    _log.Info("incia validacion de a que usuario se asigna la poliza");

                    _log.Info("obtengo clave para cifrar pdf " + datos.contratante);

                    #region  Cifrado de PDF
                    string clavePDF = "";

                    clavePDF = datos.contratante;

                    if (clavePDF.Equals(""))
                    {
                        throw new Exception("No se obtuvo la clave para encriptar el archivo PDF");

                    }
                    if (clavePDF.Length > 12)
                    {
                        if (clavePDF.StartsWith("020"))
                        {
                            clavePDF.Substring(6, 8);
                        }
                        else if (clavePDF.StartsWith("010"))
                        {
                            clavePDF.Substring(3, 11);
                        }
                    }


                    //PARA GUARDAR LA CLAVE PDF EN LA TABLA ENVIOS EXTERNOS
                    if (!clavePDF.Equals(""))
                    {
                        foreach (var us in datos.usuarios)
                        {
                            us.DNI = clavePDF;
                        }
                    }

                    #endregion

                    #region flujo aprobacion
                    if (datosPlantilla.aprobacion == 1 & datosPlantilla.firma == 0 || datosPlantilla.aprobacion == 1 & datosPlantilla.firma == 1)
                    {

                        _log.Info("se asigna la poliza al usuario establecido en la regla por que si lleva aprobacion");
                        foreach (var c in correos)
                        {
                            var aprob = _DocumentosAccess.SetAprobacion(datos.idPoliza, c.IDUSUARIO, Util.Estatus.PENDIENTE, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);

                            _DocumentosAccess.SetBitacora(datos.idPoliza, Pendientes, Util.Estatus.PENDIENTE, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, c.IDUSUARIO);
                            if (c.SE_MAIL != "" && c.SE_MAIL != null)
                            {
                                correosAenviar.Add(c.SE_MAIL.Trim());
                                _log.Info("Enviar correo.");
                            }
                        }

                        //Cifrado de PDF
                        CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                    }


                    else if (datosPlantilla.aprobacion == 0 & datosPlantilla.firma == 1)
                    { /// Lleva firma digital  
                        //0 - Si no pasara por el flujo de aprobacion     
                        _log.Info("sin aprobacion pero con firma");

                        var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                        _log.Info("inserta a Bitacora ");
                        _log.Info("Datos de entrada: IdPoliza=" + datos.idPoliza + ", Prioridad=" + Prioridad + ", Estatus=" + Util.Estatus.PRIORIDAD + ", IdGenerico=" + pd_poliza.IDGENERICO + ", IdUser=" + iduser.iduser);
                        _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                        //Cifrado de PDF
                        CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());


                        _log.Info("mueve el archivo a Prioridad");
                        _log.Info("Ruta origen: " + Archivo);
                        _log.Info("Ruta destino: " + Prioridad + "/" + datos.nombrepdf);
                        File.Move(Archivo, Prioridad + "/" + datos.nombrepdf);
                        _log.Info("Se movió el archivo PDF correctamente");
                    }
                    /// NO Lleva firma digital
                    else if (datosPlantilla.aprobacion == 0 & datosPlantilla.firma == 0)
                    {
                        _log.Info("sin aprobacion y sin  firma");

                        var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                        _log.Info("inserta a Bitacora ");
                        _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, Util.Estatus.PRIORIDAD, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                        //Cifrado de PDF
                        CifrarPDF(Archivo, clavePDF, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                        _log.Info("mueve el archivo a Prioridades");
                        _log.Info("mueve el archivo a Prioridades");
                        _log.Info("Ruta origen: " + Archivo);
                        _log.Info("Ruta destino: " + Prioridad + "/" + datos.nombrepdf);
                        File.Move(Archivo, Prioridad + "/" + datos.nombrepdf);
                    }
                    #endregion

                    #endregion

                }

                #endregion


            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);

            }
            return correosAenviar;
        }

        public void GeneradorCertificadoTablaCliente(ParametrosCargaDocumentoExterno datos)
        {
            _log.Info("Inicia GeneradorCertificado para tablas intermedias - GeneradorCertificadoTablaCliente");
            //flujo parar remplazar sessiones y crear el pdf

            var bandInterop = false;
            List<DocumentoAnexado> documentos = new List<DocumentoAnexado>();
            CertificadoCampoFe certificado = null;
            String strDNIAsegurado = "";
            try
            {
                XmlConfigurator.Configure();
                ParametrosCargaDocumentoExterno datosPlantilla = _DocumentosAccess.GetDatosDoc(datos.documentos[0].NombrePlantilla + ".rtf");
                CreacionCarpetas();

                if (datosPlantilla == null)
                {
                    _log.Info("Validación  No se encuentra la plantilla con ese nombre.");
                    throw new Exception("No se encontró ninguna plantilla con el nombre '" + datos.nombrertf + "'.");
                }


                datos.idDocumento = datosPlantilla.idDocumento;

                _log.Info("Inicia nuevo proceso de generación");

                //Validación de la póliza
                _log.Info("Verifica que la poliza exista");
                var poliza = _DocumentosAccess.GetPoliza(datos.idPoliza);

                if (poliza == null)
                {
                    throw new Exception("No se encontró la póliza.");
                }
                _log.Info("Consulta GetCertificado");
                Policy certificadoPol = _DocumentosAccess.GetCertificado(poliza.NPOLICY, datos.idCertificado);

                if (certificadoPol == null)
                {
                    _log.Info("Validación No se encuentra el certificado.");
                    throw new Exception("No se encontró el certificado.");
                }

                #region Datos de Tablas
                _log.Info("Obtiene los correos y los demas datos generales");

                var pd_poliza = new Polizas();
                _log.Info("Consulta documento RTF");
                var documentortf = _DocumentosAccess.getDocumento(datosPlantilla.idDocumento.ToString());
                _log.Info("Se consultó correctamente");
                _log.Info("Consulta GetcontadorLote");
                var contadorLote = _DocumentosAccess.GetcontadorLote(datos.lote);



                certificado = _DocumentosAccess.SolicitudCertificado(datos.idPoliza, datos.idCertificado);

                if (certificado == null)
                {
                    _log.Info("Validación No se encuentró información para generar el rtf de." + datos.documentos[0].NombrePlantilla + ".rtf");

                    throw new Exception("Validación No se encuentró información para generar el rtf de." + datos.documentos[0].NombrePlantilla + ".rtf");
                }

                _log.Info("Consulta GetRoles");
                _log.Info("Datos de entrada: " + "NPOLICY= " + poliza.NPOLICY + ", IdCertificado: " + datos.idCertificado);
                rolesUsuario rolesAsegurado = _DocumentosAccess.GetRoles(poliza.NPOLICY, datos.idCertificado);

                if (rolesAsegurado == null)
                {
                    _log.Info("no se encuentra el rol del Asegurado.");

                    throw new Exception("No se encontró el rol del Asegurado.");
                }

                _log.Info("SCLIENT: " + rolesAsegurado.SCLIENT);
                _log.Info("Consulta GetDataClient");




                _log.Info("Consulta GetMoneda");
                Moneda moneda = _DocumentosAccess.GetMoneda(poliza.NPOLICY, certificadoPol.NCERTIF);

                _log.Info("Consulta GetRegla");
                reglaAprobacion reglaApro = _DocumentosAccess.GetRegla(poliza.NCAPITAL, moneda.NCODIGINT);
                _log.Info("Consulta GetAddress");
                List<Address> direccionesAseg = _DocumentosAccess.GetAddress(rolesAsegurado.SCLIENT);
                _log.Info("Consulta primasVigencia");
                life primasVigencia = _DocumentosAccess.GetPrimas(poliza.NPOLICY, datos.idCertificado);
                _log.Info("Consulta clientes");
                Client clientes = _DocumentosAccess.GetDataClient(poliza.SCLIENT);

                _log.Info("termino Consulta clientes");
                _log.Info("Obtengo numero del nuevo lote");
                datos.lote = Convert.ToString(getNuevoLote());

                for (int i = 0; i < datos.usuarios.Count; i++)
                {

                    string cliente = datos.usuarios[i].Nombre.Trim() + " " + datos.usuarios[i].Apellido.Trim();
                    string correoCli = datos.usuarios[i].Correo.Trim();
                    _log.Info("Se guardan los datos en PD_POLIZAS");

                    _log.Info("Se guardan los datos en PD_POLIZAS datos.idPoliza" + datos.idPoliza);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.firma" + datosPlantilla.firma);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NBRANCH" + poliza.NBRANCH);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NCAPITAL" + poliza.NCAPITAL);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NPRODUCT" + poliza.NPRODUCT);
                    _log.Info("Se guardan los datos en PD_POLIZAS DateTime.Parse(primasVigencia.DSTARTDATE)" + DateTime.Parse(primasVigencia.DSTARTDATE).ToLongDateString());
                    _log.Info("Se guardan los datos en PD_POLIZAS clientes.SClieName" + clientes.SClieName);
                    _log.Info("Se guardan los datos en PD_POLIZAS certificado.NombreAsegurado" + certificado.NombreAsegurado);
                    _log.Info("Se guardan los datos en PD_POLIZAS datos.lote" + datos.lote);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.idTipoDocumento" + datosPlantilla.idTipoDocumento);
                    _log.Info("Se guardan los datos en PD_POLIZAS reglaApro.idRegla" + reglaApro.idRegla);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.idDocumento" + datosPlantilla.idDocumento);
                    _log.Info("Se guardan los datos en PD_POLIZAS certificadoPol" + certificadoPol);
                    _log.Info("Se guardan los datos en PD_POLIZAS certificadoPol.NCERTIF" + certificadoPol.NCERTIF);
                    _log.Info("Se guardan los datos en PD_POLIZAS datos.generaSaludo" + datos.generaSaludo);

                    pd_poliza = _DocumentosAccess.SetPoliza(datos.idPoliza, datosPlantilla.firma, poliza.NBRANCH, poliza.NCAPITAL, poliza.NPRODUCT,
                                                                DateTime.Parse(primasVigencia.DSTARTDATE), clientes.SClieName, certificado.NombreAsegurado,
                                                                datos.lote, datosPlantilla.idTipoDocumento, reglaApro.idRegla, datosPlantilla.idDocumento,
                                                                certificadoPol != null ? certificadoPol.NCERTIF : 0, datos.generaSaludo);
                    DateTime fecha = DateTime.Now;
                    string fechaActual = fecha.ToString("dd/MM/yyyy");

                    _log.Info("actualiza  en PD_POLIZAS");
                    var pd_actuliza = _DocumentosAccess.Update(
                            clientes != null ? clientes.SCient : "-",
                            certificadoPol != null ? certificadoPol.prima : 0,
                            primasVigencia.DSTARTDATE != "-" ? primasVigencia.DSTARTDATE : null,
                            primasVigencia.DEXPIRDAT != "-" ? primasVigencia.DEXPIRDAT : null,
                            moneda != null ? moneda.SSHORT_DES : "-",
                            "-",//ruc
                            certificado.DireccionAsegurado != null ? certificado.DireccionAsegurado : "-",
                            cliente,
                             "-",
                            correoCli,
                             "-",
                            fechaActual,
                            certificado.DireccionAsegurado != null ? certificado.DireccionAsegurado : "-",
                            primasVigencia != null ? primasVigencia.prima : 0,
                            certificadoPol.DISSUEDAT != "-" ? certificadoPol.DISSUEDAT : null,
                            certificadoPol.DEXPIRDAT != "-" ? certificadoPol.DEXPIRDAT : null,
                            datosPlantilla.idTipoDocumento,
                            pd_poliza.IDGENERICO,
                            moneda.NCODIGINT);

                }

                _log.Info("obtiene correos de  SP_CORREOSREVISORGENNORMAL");
                var correos = _DocumentosAccess.SP_CORREOSREVISORGENNORMAL(poliza.NCAPITAL, poliza.NPOLICY.ToString(), datos.idCertificado);

                if (correos.Count == 0)
                {
                    throw new Exception("La regla esta incompleta, favor de verificarla.");
                }
                #endregion

                #region RUTAS
                _log.Info("Se generan las rutas");
                Archivo = Docs + "\\" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + poliza.SCLIENT + datos.idCertificado + ".pdf";
                ArchivoSinRuta = pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + poliza.SCLIENT + datos.idCertificado + ".pdf";
                ArchivoRtf = Docs + "\\" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + poliza.SCLIENT + datos.idCertificado + ".rtf";

                #endregion

                #region Extractor
                _log.Info("obtengo documentoRTF");
                DocumentoRTF documentoRTF = _DocumentosAccess.ObtenerDocumentoRTF(datos.documentos[0].NombrePlantilla + ".rtf");
                _log.Info("termina consulta documentoRTF");
                pd_poliza.psNombreDocumento = documentoRTF.Nombre;
                pd_poliza.psRutaRTF = documentoRTF.Ruta;

                string[] nombreDoc = pd_poliza.psNombreDocumento.Split('.');
                ArchivoAUX = Docs + "\\" + nombreDoc[0] + "_" + poliza.SCLIENT + datos.idCertificado + "_c";
                string ArchivoPdf = Docs + "\\" + nombreDoc[0] + "_" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + poliza.SCLIENT + datos.idCertificado + ".pdf";

                _log.Info("consulta secciones");
                var secciones = _DocumentosAccess.GetSeccionesById(datos.idDocumento);

                if (secciones == null)
                {
                    _log.Info("Validación  No se Encontraron las sessiones del documento. " + datos.documentos[0].NombrePlantilla + ".rtf");

                    throw new Exception("Validación  No se Encontraron las sessiones del documento. " + datos.documentos[0].NombrePlantilla + ".rtf");
                }

                _log.Info("Se hace una copia del archivo RTF");

                if (File.Exists(ArchivoAUX + ".rtf"))
                {
                    _log.Info("Se hace elimina el archivo RTF");
                    File.Delete(ArchivoAUX + ".rtf");
                }
                File.Copy(pd_poliza.psRutaRTF + "\\" + pd_poliza.psNombreDocumento, ArchivoAUX + ".rtf");

                _log.Info("Se extraen los asegurados correspondientes a la póliza " + poliza.NPOLICY + " y certificado " + datos.idCertificado);


                _log.Info("Empieza el proceso para sustituir las secciones");


                // se pone esta validacion ya que se detecto que no siempre lo v
                if (datos.documentos[0].DocContratante.Equals(""))
                {
                    strDNIAsegurado = certificado.DocumentoAsegurado;
                }
                else
                {
                    strDNIAsegurado = datos.documentos[0].DocContratante;

                    if (strDNIAsegurado.StartsWith("020"))
                    {
                        strDNIAsegurado.Substring(6, 8);
                    }
                    else if (strDNIAsegurado.StartsWith("010"))
                    {

                        strDNIAsegurado.Substring(3, 11);
                    }
                }


                for (int x = 0; x < secciones.Count; x++)
                {

                    MatchCollection matchList = Regex.Matches(secciones[x].contenido, "\\[(.*?)\\]");
                    var list = matchList.Cast<Match>().Select(match => match.Value).ToList();
                    if (list.Count > 0)
                    {
                        foreach (var i in list)
                        {
                            _log.Info("Secciones i: " + i.ToString());
                            _log.Info("Secciones secciones[x].nombreSeccion: " + secciones[x].nombreSeccion.ToString());
                            switch (secciones[x].nombreSeccion)
                            {
                                case "NumPol":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString("N° " + certificado.NumeroPoliza.ToString())));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString("N° " + certificado.NumeroPoliza.ToString()));
                                    break;
                                case "Cert":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.Certificado.ToString())));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.Certificado.ToString()));
                                    break;
                                case "FechaEmision":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.FechaEmision.ToString("dd/MM/yyy"))));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.FechaEmision.ToString("dd/MM/yyy")));
                                    break;
                                case "FechaVigencia":
                                    _log.Info("Secciones certificado.FechaVigencia: " + certificado.FechaVigencia.ToString("dd/MM/yyy"));
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.FechaVigencia.ToString("dd/MM/yyy"))));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.FechaVigencia.ToString("dd/MM/yyy")));
                                    break;
                                case "FechaFinVigencia":
                                    _log.Info("Secciones certificado.FechaFinVigencia: " + certificado.FechaFinVigencia.ToString("dd/MM/yyy"));
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.FechaFinVigencia.ToString("dd/MM/yyy"))));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.FechaVigencia.ToString("dd/MM/yyy")));
                                    break;
                                case "NombreAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.NombreAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.NombreAsegurado.ToString()));
                                    break;
                                case "DocAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.TipoDocAsegurado + " " + certificado.DocumentoAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.TipoDocAsegurado + " " + certificado.DocumentoAsegurado.ToString()));
                                    break;
                                case "EmailAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.EmailAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.EmailAsegurado.ToString()));
                                    break;
                                case "FecNacAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.FechaNacimientoAsegurado.ToString("dd/MM/yyyy"))));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.FechaNacimientoAsegurado.ToString("dd/MM/yyyy")));
                                    break;
                                case "EdadAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.EdadAsegurado.ToString())));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.EdadAsegurado.ToString()));
                                    break;
                                case "PlanCert":
                                    string sPlanCert = "";
                                    if (certificado.NModulec == 1) sPlanCert = "A";
                                    else if (certificado.NModulec == 2) sPlanCert = "B";
                                    else if (certificado.NModulec == 3) sPlanCert = "C";
                                    else sPlanCert = "D";

                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(sPlanCert)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.EdadAsegurado.ToString()));
                                    break;
                                case "DireccionAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.DireccionAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.DireccionAsegurado.ToString()));
                                    break;
                                case "SexoAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.SexoAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.SexoAsegurado.ToString()));
                                    break;
                                case "NombreBen":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.NombreBeneficiario)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.NombreBeneficiario.ToString()));
                                    break;
                                case "DocBen":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.TipoDocBeneficiario + " " + certificado.DocumentoBeneficiario)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.TipoDocBeneficiario + " " + certificado.DocumentoBeneficiario.ToString()));
                                    break;
                                case "RelacionBenAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.RelacionBeneficiario)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.RelacionBeneficiario.ToString()));
                                    break;
                                case "TelefonoAseg":
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificado.TelefonoAsegurado)));
                                    //documento = documento.Replace("@" + secciones[x].nombreSeccion, codificarString(certificado.TelefonoAsegurado.ToString()));
                                    break;
                                case "Prc":
                                    string prc = certificado.NombreBeneficiario != "" ? "100%" : "";
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(prc)));
                                    break;
                            }
                        }
                    }
                    else
                    {

                    }

                }

                _log.Info("Termino de  sustituir las secciones en el archivo");



                _log.Info("Se sustituyen las secciones en el archivo");

                ArchivoAUX = ArchivoAUX + ".rtf";


                #region interop
                //for para hacer reintentos de abrir interop por que en produccion falla la primera vez
                _log.Info("inicia proceso para abrir interop");
                for (int i = 0; i <= 20; i++)
                {
                    if (bandInterop == false)
                    {
                        _log.Info("intentando abrir interop intento numero " + i);

                        bandInterop = metodoInteroP(ArchivoAUX, ArchivoPdf, i, ArchivoRtf, datos);

                        if (bandInterop == false)
                        {
                            _log.Info("fallo al  abrir interop intento numero " + i);
                            System.Threading.Thread.Sleep(3000);

                            if (i == 14)
                            {
                                throw new Exception("-No se pudo recuperar el generador de clases COM para el componente con CLSID {000209FF-0000-0000-C000-000000000046} debido al siguiente error: 8000401a El proceso del servidor no se pudo iniciar debido a que la identidad configurada no es correcta. Compruebe el nombre del usuario y la contraseña. (Excepción de HRESULT: 0x8000401A).");
                            }
                        }
                    }
                }
                #endregion


                #endregion

                #region Conversion a PDF
                _log.Info("Se pasara a convertir a PDF");

                PdfSharp.Pdf.PdfDocument outPdf = new PdfSharp.Pdf.PdfDocument();
                List<PdfSharp.Pdf.PdfDocument> pdf = new List<PdfSharp.Pdf.PdfDocument>();

                _log.Info("Se pasara a abrir el pdf " + ArchivoPdf);
                PdfSharp.Pdf.PdfDocument doc1 = PdfSharp.Pdf.IO.PdfReader.Open(ArchivoPdf, PdfDocumentOpenMode.Import);
                pdf.Add(doc1);

                _log.Info("Se pasara a copiar paginas");

                CopiarPaginas(pdf, outPdf, documentos);

                foreach (var p in pdf)
                {
                    p.Close();
                }

                _log.Info("Se termino de procesar");
                File.Delete(ArchivoPdf);

                outPdf.Options.FlateEncodeMode = PdfFlateEncodeMode.BestCompression;
                outPdf.Options.UseFlateDecoderForJpegImages = PdfUseFlateDecoderForJpegImages.Automatic;
                outPdf.Options.NoCompression = false;
                outPdf.Options.CompressContentStreams = true;
                _log.Info("se guarda PDF");
                outPdf.Save(Archivo);
                outPdf.Close();
                Directory.CreateDirectory(PendientesRTF);
                File.Move(ArchivoAUX, PendientesRTF + "\\" + ArchivoSinRuta.Split('.')[0] + ".rtf");
                #endregion

                #region Envio a revisor
                _log.Info("Se realiza el proceso para enviar al Revisor");
                var estatus = _DocumentosAccess.getEstatus();
                int estPendiente = 0;
                int estFirma = 0;
                int estPrioridad = 0;

                for (int i = 0; i < estatus.Count; i++)
                {
                    switch (estatus[i].nivel)
                    {
                        case "P": estPendiente = estatus[i].idNivel; break;
                        case "F": estFirma = estatus[i].idNivel; break;
                        case "C": estPrioridad = estatus[i].idNivel; break;
                    }
                }

                _log.Info("incia validacion de a que usuario se asigna la poliza");
                //entra si es con aprobacion y sin firma o con aprobacion con firma
                if (documentortf.llevaAprobacion == 1 & documentortf.llevaFirma == 0 || documentortf.llevaAprobacion == 1 & documentortf.llevaFirma == 1)
                {
                    _log.Info("obtiene ADMINPD");
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("se asigna la poliza al usuario establecido en la regla por que si lleva aprobacion");

                    foreach (var c in correos)
                    {

                        if (c.SE_MAIL != null)
                        {
                            var aprob = _DocumentosAccess.SetAprobacion(datos.idPoliza, c.IDUSUARIO, estPendiente, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, _Asignada, _Emitida);


                            _DocumentosAccess.SetBitacora(datos.idPoliza, Pendientes, estPendiente, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, c.IDUSUARIO);


                            _log.Info("valida si es una poliza o varias las que se enviaran en correo ");
                            ///SI ES UNA POLIZA MANDA CORREO con documento
                            if (contadorLote.contadorPolizas == 0)
                            {
                                System.IO.FileStream stream = File.Open(Archivo, FileMode.Open);
                                _CorreoLogic.Enviar(c.SE_MAIL, stream, ArchivoSinRuta, "Tiene la siguiente póliza en espera de aprobación.");
                                stream.Close();
                            }
                            ///SI YA SON DOS MANDA CORREO CON UN MENSAJE DE QUE TIENES UN LOTE PENDIENTE POR APROBAR
                            else if (contadorLote.contadorPolizas == 1)
                            {
                                _CorreoLogic.Enviar(c.SE_MAIL, null, "", "Tienes el lote '" + datos.lote + "' de pólizas en espera de aprobación.");

                            }

                        }
                    }

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());


                    _log.Info("se movera el archivo a " + Pendientes);
                    File.Move(Archivo, Pendientes + "\\" + ArchivoSinRuta);
                    datos.rutaDirectorio = Pendientes + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;


                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;



                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }

                }

                //no pasa por ell flujo de aprobacion
                else if (documentortf.llevaAprobacion == 0 & documentortf.llevaFirma == 1)
                { /// Lleva firma digital estFirma estatus 5
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("sin aprobacion pero con firma");
                    _log.Info("inserta a SetSinAprobacion sin aprobacion pero con firma");
                    var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, estFirma, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, _Asignada, _Emitida);
                    _log.Info("inserta a Bitacora");
                    _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, estFirma, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                    datos.nombrepdf = Archivo.Split('\\')[Archivo.Split('\\').Length - 1];
                    _log.Info("mueve el archivo a Prioridad");
                    _log.Info("Ruta origen: " + Archivo);
                    _log.Info("Ruta destino: " + Prioridad + "\\" + datos.nombrepdf);
                    File.Move(Archivo, Prioridad + "/" + ArchivoSinRuta);
                    _log.Info("Se movió el archivo PDF correctamente");

                    datos.rutaDirectorio = Prioridad + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;


                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;



                        _log.Info("se insertan datos en info usuarios externos");
                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }
                }

                /// NO Lleva firma digital
                else if (documentortf.llevaAprobacion == 0 & documentortf.firma == 0)
                {
                    datos.nombrepdf = ArchivoSinRuta;
                    _log.Info("sin aprobacion y sin  firma");
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("inserta a SetSinAprobacion ");
                    var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, estPrioridad, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                    _log.Info("inserta a Bitacora ");
                    _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, estPrioridad, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                    datos.nombrepdf = Archivo.Split('\\')[Archivo.Split('\\').Length - 1];
                    _log.Info("mueve el archivo a Prioridades");
                    _log.Info("Ruta origen: " + Archivo);
                    _log.Info("Ruta destino: " + Prioridad + "\\" + datos.nombrepdf);
                    File.Move(Archivo, Prioridad + "/" + ArchivoSinRuta);
                    _log.Info("Se movió el archivo PDF correctamente");

                    datos.rutaDirectorio = Prioridad + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;

                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;




                        _log.Info("se insertan datos en info usuarios externos");

                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }
                }
                #endregion            
            }
            catch (Exception ex)
            {
                _log.Info("Error: " + ex.Message);
                _log.Info("Se eliminaran los archivos ");

                if (File.Exists(ArchivoAUX))
                {
                    File.Delete(ArchivoAUX);
                }
                if (File.Exists(ArchivoRtf))
                {
                    File.Delete(ArchivoRtf);
                }


                throw new Exception(ex.Message);
            }
        }

        public static string codificarString(string s)
        {
            StringBuilder returned = new StringBuilder();
            foreach (char c in s)
            {
                returned.Append(codificarChar(c));
            }
            return returned.ToString();
        }

        public static string codificarChar(char c)
        {
            int intCode = Convert.ToInt32(c);
            if (char.IsLetter(c) && intCode < 0x80)
            {
                return c.ToString();
            }
            return "\\u" + intCode + "?";
        }

        public void CopiarPaginas(List<PdfSharp.Pdf.PdfDocument> from, PdfSharp.Pdf.PdfDocument to, List<DocumentoAnexado> anexo)
        {
            try
            {
                int fromCount = from[0].PageCount;

                if (!ConstanciaAsegurados) //La constancia de asegurados no se agregara en el documento
                {
                    fromCount = fromCount - 1;
                }

                if (anexo == null)
                {
                    _log.Info("Solo se copiaran paginas del archivo principal");
                    for (int i = 0; i < fromCount; i++)
                    {
                        to.AddPage(from[0].Pages[i]);///se agregan a l doc destino
                    }
                }
                else
                {
                    if (anexo.Count == 0)
                    {
                        _log.Info("Solo se copiaran paginas del archivo principal");
                        for (int i = 0; i < fromCount; i++)
                        {
                            to.AddPage(from[0].Pages[i]);///se agregan a l doc destino
                        }
                    }
                    else
                    {
                        _log.Info("Se añadiran clausulas al documento");
                        for (int i = 0; i < fromCount; i++) //Ciclo principal para formar el documento principal
                        {
                            for (int d = 1; d < from.Count; d++)//Ciclo que recorre todos los documentos
                            {
                                foreach (var doc in anexo)
                                {
                                    if (doc.url == from[d].FullPath) //Verificar el documento que se va analizar
                                    {
                                        int pegar = i - doc.pagina;
                                        if (pegar == 1) //Checar que si la pagina esta en la posicion para pegar
                                        {
                                            for (int x = 0; x < from[d].PageCount; x++)
                                            {
                                                to.AddPage(from[d].Pages[x]); //Pega todo el documeto 
                                            }
                                            //from.Remove(from[d]); //Se elimina de documento anexados para evitar que de otra vuelta
                                            break;
                                        }
                                    }
                                }
                            }
                            to.AddPage(from[0].Pages[i]);//despues añade la pagina que seguia
                        }
                    }
                }
                //Por si se pasa de la ultima pagina, lo pone al final del documento
                _log.Info("pegar ultima en adelante");
                if (anexo != null)
                {
                    for (int d = 1; d < from.Count; d++)//Ciclo que recorre todos los documentos
                    {
                        foreach (var doc in anexo)
                        {
                            if (doc.url == from[d].FullPath) //Verificar el documento que se va analizar
                            {
                                if ((doc.pagina + 1) >= fromCount) //Checar que esa clausula excedio la ultima pagina del documento
                                {
                                    _log.Info("se añadiran " + from[d].PageCount + " paginas");
                                    for (int x = 0; x < from[d].PageCount; x++)
                                    {
                                        to.AddPage(from[d].Pages[x]); //Pega todo el documeto 
                                    }
                                    //from.Remove(from[d]); //Se elimina de documento anexados para evitar que de otra vuelta
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                _log.Info("ERROR: " + ex.Message);
                throw;
            }
        }

        public void validaDatosNull(ParametrosCargaDocumentoExterno datos)
        {
            try
            {
                _log.Info("valida Datos de informacionUsuarios ");
                #region valida informacionUsuarios
                for (int i = 0; i < datos.usuarios.Count; i++)
                {
                    if (datos.usuarios[i].Nombre.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el Nombre del algún usuario está vacío.");
                    }
                }
                for (int i = 0; i < datos.usuarios.Count; i++)
                {
                    if (datos.usuarios[i].Correo.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el Correo del algún usuario está vacío.");
                    }
                }
                for (int i = 0; i < datos.usuarios.Count; i++)
                {
                    if (datos.documentos[0].NombrePlantilla != "Solicitud Certificado Clausulas Campo Fe" && datos.usuarios[i].DNI.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el DNI del algún usuario está vacío.");
                    }
                }
                for (int i = 0; i < datos.usuarios.Count; i++)
                {
                    if (datos.usuarios[i].Documentos.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios)  algún Documento del usuario está vacío.");
                    }
                }
                #endregion

                #region valida informacionDocumentos
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Nombre.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Nombre del algún documento está vacío.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Poliza.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) la Póliza del algún documento está vacía.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Certificado.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Certificado del algúna Póliza está vacía.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].NombrePlantilla.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Nombre de Plantilla del algúna Póliza está vacío.");
                    }
                }

                #endregion
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);

            }
        }

        public void validaDatosSiPolizaNoExiste(ParametrosCargaDocumentoExterno datos)
        {
            try
            {
                #region valida informacionDocumentos
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Ramo.ToString().Trim() == "" || datos.documentos[i].Ramo.ToString().Trim() == "-1")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Ramo no Puede ser cero o vacío.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Producto.ToString().Trim() == "" || datos.documentos[i].Producto.ToString().Trim() == "-1")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Producto no Puede ser cero o vacío.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].DocContratante.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Contratante no Puede ser cero o vacío.");
                    }
                }
                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Prima.ToString().Trim() == "" || datos.documentos[i].Prima.ToString().Trim() == "-1")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) la prima no Puede ser vacía.");
                    }
                }
                #endregion
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);

            }
        }

        private void CifrarPDF(string path, string dni, string poliza, string certificado)
        {
            string mensajeProceso = "";
            string password;
            string rutaCsv = _ParametrosDataAccess.GetParameterByClave(Params.DOC_FIR).parametro;
            _log.Info("Inicio de proceso de cifrado de documento PDF");
            try
            {
                _log.Info("Se generará la contraseña");
                var dateBytes = System.Text.Encoding.UTF8.GetBytes(DateTime.UtcNow.ToString("F"));
                password = dni;
                _log.Info("Se creo correctamente la contraseña");

                string nombrePDFCifrado = path.Replace(".pdf", "_cifrado.pdf");
                _log.Info("Carga de PDF original: " + path);
                using (Stream pdfOrigen = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    using (iTextSharp.text.pdf.PdfReader pdfReaderOrigen = new iTextSharp.text.pdf.PdfReader(pdfOrigen))
                    {
                        _log.Info("Se cargó correctamente el PDF original: " + path);
                        _log.Info("Creación de PDF cifrado: " + nombrePDFCifrado);
                        using (Stream pdfCifrado = new FileStream(nombrePDFCifrado, FileMode.Create, FileAccess.Write, FileShare.None))
                        {
                            _log.Info("Se creó correctamente el PDF cifrado: " + nombrePDFCifrado);
                            PdfEncryptor.Encrypt(pdfReaderOrigen, pdfCifrado, PdfWriter.STRENGTH40BITS, password, password,
                                 PdfWriter.AllowPrinting | PdfWriter.AllowModifyContents |
                                 PdfWriter.AllowModifyAnnotations | PdfWriter.AllowCopy);
                            _log.Info("Se cifró el PDF correctamente;");
                        }
                    }
                }
                _log.Info("Remplazo de documento original por documento cifrado");
                File.Delete(path);
                File.Copy(nombrePDFCifrado, path);
                File.Delete(nombrePDFCifrado);
                _log.Info("Se remplazó el documento correctamente");


                mensajeProceso = "correctamente";
            }
            catch (Exception exc)
            {
                _log.Error("Ocurrió un error al cifrar el documento: " + exc.Message);

                mensajeProceso = "con errores";
                throw exc;
            }
            finally
            {
                _log.Info("Terminó proceso de cifrado " + mensajeProceso);
            }
        }
        public bool metodoInteroP(string ArchivoAUX, string ArchivoPdf, int i, string ArchivoRtf, ParametrosCargaDocumentoExterno datos)
        {

            Microsoft.Office.Interop.Word.Application wordApp = new Microsoft.Office.Interop.Word.Application(); ;
            Microsoft.Office.Interop.Word.Document wordDoc = null;

            var bandInterop = false;
            try
            {
                _log.Info("Inicia proceso de interop");

                _log.Info("***********msWord***********" + wordApp.ToString());
                wordApp.Visible = false;
                _log.Info("***********msWord.Visible***********" + wordApp.ToString());
                wordDoc = wordApp.Documents.Open(ArchivoAUX);
                bandInterop = true;
                _log.Info("***********msWord.Documents.Open(ArchivoAUX)***********" + wordApp.ToString());
                wordDoc.SaveAs2(ArchivoPdf, WdSaveFormat.wdFormatPDF);
                _log.Info("*********** wordDoc.SaveAs2(ArchivoPdf, WdSaveFormat.wdFormatPDF);***********" + wordApp.ToString());

                //wordDoc.PrintOut(false);
                wordDoc.Close(false);
                wordApp.Quit(false);

                _log.Info("termino el interop exitosamente y se cerro el archivo");

                return true;
            }
            catch (Exception ex)
            {
                if (bandInterop)
                {
                    wordDoc.Close();
                    wordApp.Quit();
                }

                _log.Info("Error CATH, Metodo Interop: " + ex.Message);

                if (i == 14)
                {
                    _log.Info("Error: " + ex.Message);
                    _log.Info("Se eliminaran los archivos ");

                    if (File.Exists(ArchivoAUX))
                    {
                        File.Delete(ArchivoAUX);
                    }
                    if (File.Exists(ArchivoRtf))
                    {
                        File.Delete(ArchivoRtf);
                    }

                    throw new Exception(ex.Message);
                }

                return false;
            }
            finally
            {
                //////Release all Interop objects.
                if (wordDoc != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordDoc);
                if (wordApp != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(wordApp);
                wordDoc = null;
                wordApp = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        public void validaPlantilla(ParametrosCargaDocumentoExterno datos)
        {
            foreach (var doc in datos.documentos)
            {
                datos.nombrertf = doc.NombrePlantilla.Trim() + ".rtf";

                ParametrosCargaDocumentoExterno datosPlantilla = _DocumentosAccess.GetDatosDoc(datos.nombrertf);

                string[] nombreDocumento = datos.nombrertf.Split('.');
                if (datosPlantilla == null)
                {
                    _log.Info("No se encontró ninguna plantilla con el nombre '" + nombreDocumento[0] + "'.");
                    throw new Exception("No se encontró ninguna plantilla con el nombre '" + nombreDocumento[0] + "'.");
                }
                else
                {
                    datos.documentos[0].IdTipoConsulta = datosPlantilla.idTipoConsulta;
                    datos.documentos[0].GeneraSaludo = datosPlantilla.generaSaludo;
                    datos.documentos[0].IdTipoAccion = datosPlantilla.idTipoAccion;
                }


            }
        }
        public void validaDatosCertificadoTablaIntermedia(ParametrosCargaDocumentoExterno datos)
        {
            try
            {
                _log.Info("valida Datos de informacionUsuarios ");

                #region valida informacionUsuarios
                for (int i = 0; i < datos.usuarios.Count; i++)
                {
                    if (datos.usuarios[i].Nombre.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el Nombre del algún usuario está vacío.");
                    }
                    if (datos.usuarios[i].Correo.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el Correo del algún usuario está vacío.");
                    }
                }
                //for (int i = 0; i < datos.usuarios.Count; i++)
                //{
                //    if (datos.usuarios[i].Correo.ToString().Trim() == "")
                //    {
                //        throw new Exception("Favor de verificar el JSON (informacionUsuarios) el Correo del algún usuario está vacío.");
                //    }
                //}

                #endregion

                #region valida informacionDocumentos

                for (int i = 0; i < datos.documentos.Count; i++)
                {
                    if (datos.documentos[i].Poliza.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) la Póliza de algún documento está vacía.");
                    }
                    if (datos.documentos[i].Certificado.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Certificado de algúna Póliza está vacía.");
                    }
                    if (datos.documentos[i].NombrePlantilla.ToString().Trim() == "")
                    {
                        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Nombre de Plantilla de algúna Póliza está vacío.");
                    }
                }
                //for (int i = 0; i < datos.documentos.Count; i++)
                //{
                //    if (datos.documentos[i].Certificado.ToString().Trim() == "")
                //    {
                //        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Certificado de algúna Póliza está vacía.");
                //    }
                //}
                //for (int i = 0; i < datos.documentos.Count; i++)
                //{
                //    if (datos.documentos[i].NombrePlantilla.ToString().Trim() == "")
                //    {
                //        throw new Exception("Favor de verificar el JSON (informacionDocumentos) el Nombre de Plantilla de algúna Póliza está vacío.");
                //    }
                //}
                #endregion
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message);

            }
        }
        public void GeneradorCertificadoTablaIntermedia(ParametrosCargaDocumentoExterno datos)

        {
            //este modelo de certificado no tiene flujo con aprobacion

            _log.Info("Inicia GeneradorCertificado obteniendo datos de tablas intermedias" + datos.documentos[0].NombrePlantilla.ToString());

            validaDatosCertificadoTablaIntermedia(datos);

            var bandInterop = false;
            List<DocumentoAnexado> documentos = new List<DocumentoAnexado>();
            CertificadoCajaLosAndes certificadoTablaIntermedia = null;
            String strDNIAsegurado = "";
            DateTime fecha = DateTime.Now;
            string fechaActual = fecha.ToString("dd/MM/yyyy");
            try
            {
                XmlConfigurator.Configure();
                ParametrosCargaDocumentoExterno datosPlantilla = _DocumentosAccess.GetDatosDoc(datos.documentos[0].NombrePlantilla + ".rtf");
                CreacionCarpetas();

                #region Datos de Tablas
                if (datosPlantilla == null)
                {
                    _log.Info("Validación  No se encuentra la plantilla con ese nombre.");
                    throw new Exception("No se encontró ninguna plantilla con el nombre '" + datos.nombrertf + "'.");
                }


                datos.idDocumento = datosPlantilla.idDocumento;

                _log.Info("Inicia nuevo proceso de generación");

                //Validación de la póliza
                _log.Info("Verifica que la poliza exista en la tabla CONFIG_REG_CLIENTES");
                var poliza = _DocumentosAccess.GetPolizaLosAndes(datos.idPoliza, datosPlantilla.idRamo);

                if (poliza == null)
                {
                    throw new Exception("No se encontró la póliza.");
                }

                _log.Info("Consulta GetPoliza");

                var datosPoliza = _DocumentosAccess.GetPoliza(datos.idPoliza);

                if (datosPoliza == null)
                {
                    throw new Exception("No se encontró la póliza en tabla Npolicy.");
                }

                _log.Info("Consulta GetCertificado");

                PolizaLosAndes certificadoPol = _DocumentosAccess.GetCertificadoTablaIntermedia(poliza.Tablaconfigurada.Trim(), datos.idPoliza, datos.idCertificado);

                if (certificadoPol == null)
                {
                    _log.Info("Validación No se encuentra el certificado.");
                    throw new Exception("No se encontró el certificado, en la tabla " + poliza.Tablaconfigurada.Trim());
                }


                _log.Info("Obtiene los correos y los demas datos generales");

                var pd_poliza = new Polizas();
                _log.Info("Consulta documento RTF");
                var documentortf = _DocumentosAccess.getDocumento(datosPlantilla.idDocumento.ToString());
                _log.Info("Se consultó correctamente");
                _log.Info("Consulta GetcontadorLote");
                var contadorLote = _DocumentosAccess.GetcontadorLote(datos.lote);
                _log.Info("Consulta GetRoles");
                _log.Info("Datos de entrada: " + "NPOLICY= " + datos.idPoliza + ", IdCertificado: " + datos.idCertificado);

                _log.Info("Consulta clientes");
                Client clientes = _DocumentosAccess.GetDataClientCertTablaIntermedia(certificadoPol.Siddoc);

                if (clientes == null)
                {
                    _log.Info("Validación  No se encuentra el cliente. ");
                    throw new Exception("Validación  No se encuentra el cliente.");
                }

                _log.Info("termino Consulta clientes");
                _log.Info("Obtengo numero del nuevo lote");
                datos.lote = Convert.ToString(getNuevoLote());

                certificadoTablaIntermedia = _DocumentosAccess.getCertificadoTablaIntermedia(datos.idPoliza, datos.idCertificado, clientes.SCient);


                List<Correos> correos = _DocumentosAccess.SP_CORREOSREVISOR(certificadoPol.NCAPITAL, datosPlantilla.idMoneda);

                if (correos.Count == 0)
                {
                    _log.Info("Validación  La regla está incompleta.");

                    throw new Exception("La regla está incompleta, favor de verificarla.");
                }

                _log.Info("obtiene la regla de aprobacion");
                reglaAprobacion reglaApro = _DocumentosAccess.GetRegla(certificadoPol.NCAPITAL, datosPlantilla.idMoneda);

                if (reglaApro == null)
                {
                    _log.Info("Validación  No se encuentra la regla de Aprobación.");

                    throw new Exception("No se encontró la regla de Aprobacion para el Documento " + datos.nombrertf);
                }

                for (int i = 0; i < datos.usuarios.Count; i++)
                {

                    string cliente = datos.usuarios[i].Nombre.Trim() + " " + datos.usuarios[i].Apellido.Trim();
                    string correoCli = datos.usuarios[i].Correo.Trim();
                    _log.Info("Se guardan los datos en PD_POLIZAS");

                    _log.Info("Se guardan los datos en PD_POLIZAS datos.idPoliza" + datos.idPoliza);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.firma" + datosPlantilla.firma);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NBRANCH" + poliza.NBRANCH);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NCAPITAL" + poliza.NCAPITAL);
                    _log.Info("Se guardan los datos en PD_POLIZAS poliza.NPRODUCT" + poliza.NPRODUCT);
                    //_log.Info("Se guardan los datos en PD_POLIZAS DateTime.Parse(primasVigencia.DSTARTDATE)" + DateTime.Parse(primasVigencia.DSTARTDATE).ToLongDateString());
                    _log.Info("Se guardan los datos en PD_POLIZAS clientes.SClieName" + clientes.SClieName);
                    //_log.Info("Se guardan los datos en PD_POLIZAS certificado.NombreAsegurado" + certificado.NombreAsegurado);
                    _log.Info("Se guardan los datos en PD_POLIZAS datos.lote" + datos.lote);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.idTipoDocumento" + datosPlantilla.idTipoDocumento);
                    _log.Info("Se guardan los datos en PD_POLIZAS reglaApro.idRegla" + reglaApro.idRegla);
                    _log.Info("Se guardan los datos en PD_POLIZAS datosPlantilla.idDocumento" + datosPlantilla.idDocumento);
                    _log.Info("Se guardan los datos en PD_POLIZAS certificadoPol" + certificadoPol);
                    //_log.Info("Se guardan los datos en PD_POLIZAS certificadoPol.NCERTIF" + certificadoPol.NCERTIF);
                    _log.Info("Se guardan los datos en PD_POLIZAS datos.generaSaludo" + datos.generaSaludo);

                    pd_poliza = _DocumentosAccess.SetPoliza(datos.idPoliza, datosPlantilla.firma, datosPoliza.NBRANCH, certificadoPol.NCAPITAL, datosPoliza.NPRODUCT,
                                                                DateTime.Now, "CAJA RURAL DE AHORRO Y CREDITO LOS ANDES S.A.", certificadoTablaIntermedia.NombreAsegurado,
                                                                datos.lote, datosPlantilla.idTipoDocumento, reglaApro.idRegla, datosPlantilla.idDocumento,
                                                                datos.idCertificado, datos.generaSaludo);

                    _log.Info("actualiza  en PD_POLIZAS");
                    var pd_actuliza = _DocumentosAccess.Update(
                            clientes != null ? clientes.SCient : "-",
                            0,
                           fechaActual,
                           fechaActual,
                            "-",//ruc
                            "-",//moneda
                            certificadoTablaIntermedia.DireccionAsegurado,//direccion asegurado 1
                            cliente,
                            "-.",//sexo asegurado
                            correoCli,
                             "-",
                            fechaActual,
                            certificadoTablaIntermedia.DireccionAsegurado,//direccion asegurado 2
                            0,
                             fechaActual,
                             fechaActual,
                            datosPlantilla.idTipoDocumento,
                            pd_poliza.IDGENERICO,
                            0);

                }

                #endregion

                #region RUTAS
                _log.Info("Se generan las rutas");
                Archivo = Docs + "\\" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + clientes.SCient + datos.idCertificado + ".pdf";
                ArchivoSinRuta = pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + clientes.SCient + datos.idCertificado + ".pdf";
                ArchivoRtf = Docs + "\\" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + clientes.SCient + datos.idCertificado + ".rtf";

                #endregion

                #region Extractor
                _log.Info("obtengo documentoRTF");
                DocumentoRTF documentoRTF = _DocumentosAccess.ObtenerDocumentoRTF(datos.documentos[0].NombrePlantilla + ".rtf");
                _log.Info("termina consulta documentoRTF");
                pd_poliza.psNombreDocumento = documentoRTF.Nombre;
                pd_poliza.psRutaRTF = documentoRTF.Ruta;

                string[] nombreDoc = pd_poliza.psNombreDocumento.Split('.');
                ArchivoAUX = Docs + "\\" + nombreDoc[0] + "_" + clientes.SCient + datos.idCertificado + "_c";
                string ArchivoPdf = Docs + "\\" + nombreDoc[0] + "_" + pd_poliza.IDGENERICO + "_" + poliza.NBRANCH + "_" + clientes.SCient + datos.idCertificado + ".pdf";

                _log.Info("consulta secciones");
                var secciones = _DocumentosAccess.GetSeccionesById(datos.idDocumento);

                if (secciones == null)
                {
                    _log.Info("Validación  No se Encontraron las sessiones del documento. " + datos.documentos[0].NombrePlantilla + ".rtf");

                    throw new Exception("Validación  No se Encontraron las sessiones del documento. " + datos.documentos[0].NombrePlantilla + ".rtf");
                }

                _log.Info("Se hace una copia del archivo RTF");

                if (File.Exists(ArchivoAUX + ".rtf"))
                {
                    _log.Info("Se hace elimina el archivo RTF");
                    File.Delete(ArchivoAUX + ".rtf");
                }
                File.Copy(pd_poliza.psRutaRTF + "\\" + pd_poliza.psNombreDocumento, ArchivoAUX + ".rtf");

                _log.Info("Se extraen los asegurados correspondientes a la póliza " + datos.idPoliza + " y certificado " + datos.idCertificado);
                _log.Info("datos.documentos[0].DocContratante " + datos.documentos[0].DocContratante + " y certificadoTablaIntermedia.DocumentoAsegurado " + certificadoTablaIntermedia.DocumentoAsegurado);


                _log.Info("Empieza el proceso para sustituir las secciones");


                //se pone esta validacion por que no todo el tiempo lo envian y es para q lo saque en automatico encaso de venir vacio
                if (datos.documentos[0].DocContratante.Equals(""))
                {
                    strDNIAsegurado = certificadoTablaIntermedia.DocumentoAsegurado.Trim();
                }
                else
                {
                    strDNIAsegurado = datos.documentos[0].DocContratante;
                    if (strDNIAsegurado.Length > 12)
                    {
                        if (strDNIAsegurado.StartsWith("020"))
                        {
                            strDNIAsegurado.Substring(6, 8);
                        }
                        else if (strDNIAsegurado.StartsWith("010"))
                        {
                            strDNIAsegurado.Substring(3, 11);
                        }
                    }
                }
                _log.Info("strDNIAsegurado " + strDNIAsegurado);

                if (strDNIAsegurado.Equals(""))
                {

                    throw new Exception("Error al obtener la clave para encriptar el archivo PDF");

                }
                for (int x = 0; x < secciones.Count; x++)
                {

                    MatchCollection matchList = Regex.Matches(secciones[x].contenido, "\\[(.*?)\\]");
                    _log.Info("matchList " + matchList.ToString() + "secciones.Count " + secciones.Count);
                    var list = matchList.Cast<Match>().Select(match => match.Value).ToList();
                    _log.Info("matchList " + list.Count.ToString());
                    if (list.Count > 0)
                    {
                        foreach (var i in list)
                        {
                            _log.Info("secciones[x].nombreSeccion" + secciones[x].nombreSeccion + "secciones[x].nombreSeccion" + secciones[x].nombreSeccion);
                            switch (secciones[x].nombreSeccion)
                            {
                                case "FechaEmision":
                                    _log.Info("certificadoPol.FechaEmision.ToString()" + DateTime.ParseExact(certificadoPol.FechaEmision.ToString(), "yyyymmdd", CultureInfo.InvariantCulture).ToString("dd/MM/yyyy") + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(DateTime.ParseExact(certificadoPol.FechaEmision.ToString(), "yyyymmdd", CultureInfo.InvariantCulture).ToString("dd/MM/yyyy"))));
                                    break;
                                case "NombreAseg":
                                    _log.Info("certificadoTablaIntermedia.NombreAsegurado.ToString()" + certificadoTablaIntermedia.NombreAsegurado.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.NombreAsegurado)));
                                    break;
                                case "DireccionAseg":
                                    _log.Info("certificadoTablaIntermedia.NombreAsegurado " + certificadoTablaIntermedia.NombreAsegurado.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.DireccionAsegurado)));
                                    break;
                                case "NombreBen1":
                                    _log.Info("certificadoTablaIntermedia.NombreAsegurado " + certificadoTablaIntermedia.NombreBeneficiario1.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.NombreBeneficiario1)));
                                    break;
                                case "DireccionBen1":
                                    _log.Info("certificadoTablaIntermedia.DireccionBeneficiario1 " + certificadoTablaIntermedia.DireccionBeneficiario1.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.DireccionBeneficiario1)));
                                    break;
                                case "RelacionBen1":
                                    _log.Info("certificadoTablaIntermedia.RelacionBeneficiario1 " + certificadoTablaIntermedia.RelacionBeneficiario1.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.RelacionBeneficiario1)));
                                    break;
                                case "PorcBen1":
                                    _log.Info("certificadoTablaIntermedia.PorcentajeBeneficiario1 " + certificadoTablaIntermedia.PorcentajeBeneficiario1.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.PorcentajeBeneficiario1)));
                                    break;
                                case "NombreBen2":
                                    _log.Info("certificadoTablaIntermedia.NombreBeneficiario2 )" + certificadoTablaIntermedia.NombreBeneficiario2.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.NombreBeneficiario2)));
                                    break;
                                case "DireccionBen2":
                                    _log.Info("certificadoTablaIntermedia.DireccionBeneficiario2 " + certificadoTablaIntermedia.DireccionBeneficiario2.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.DireccionBeneficiario2)));
                                    break;
                                case "RelacionBen2":
                                    _log.Info("certificadoTablaIntermedia.RelacionBeneficiario2 " + certificadoTablaIntermedia.RelacionBeneficiario2.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.RelacionBeneficiario2)));
                                    break;
                                case "PorcBen2":
                                    _log.Info("certificadoTablaIntermedia.PorcentajeBeneficiario2 " + certificadoTablaIntermedia.PorcentajeBeneficiario2.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.PorcentajeBeneficiario2)));
                                    break;
                                case "PlanCertificado":
                                    _log.Info("certificadoTablaIntermedia.PlanCertificado " + certificadoTablaIntermedia.PlanCertificado.ToString() + "i" + i.ToString());
                                    File.WriteAllText(ArchivoAUX + ".rtf", System.Text.RegularExpressions.Regex.Replace(File.ReadAllText(ArchivoAUX + ".rtf"), "@" + secciones[x].nombreSeccion, codificarString(certificadoTablaIntermedia.PlanCertificado)));
                                    break;
                            }
                        }
                    }

                }

                _log.Info("Termino de  sustituir las secciones en el archivos " + ArchivoAUX);


                _log.Info("Se sustituyen las secciones en el archivo");

                ArchivoAUX = ArchivoAUX + ".rtf";


                #region interop
                //for para hacer reintentos de abrir interop por que en produccion falla la primera vez
                _log.Info("inicia proceso para abrir interop");
                for (int i = 0; i <= 15; i++)
                {
                    if (bandInterop == false)
                    {
                        _log.Info("intentando abrir interop intento numero " + i);

                        bandInterop = metodoInteroP(ArchivoAUX, ArchivoPdf, i, ArchivoRtf, datos);

                        if (bandInterop == false)
                        {
                            _log.Info("fallo al  abrir interop intento numero " + i);
                            System.Threading.Thread.Sleep(3000);

                            if (i == 15)
                            {
                                throw new Exception("No se pudo recuperar el generador de clases COM para el componente con CLSID {000209FF-0000-0000-C000-000000000046} debido al siguiente error: 8000401a El proceso del servidor no se pudo iniciar debido a que la identidad configurada no es correcta. Compruebe el nombre del usuario y la contraseña. (Excepción de HRESULT: 0x8000401A).");
                            }
                        }
                    }

                }
                #endregion


                #endregion

                #region Conversion a PDF
                _log.Info("Se pasara a convertir a PDF");

                PdfSharp.Pdf.PdfDocument outPdf = new PdfSharp.Pdf.PdfDocument();
                List<PdfSharp.Pdf.PdfDocument> pdf = new List<PdfSharp.Pdf.PdfDocument>();

                _log.Info("Se pasara a abrir el pdf " + ArchivoPdf);
                PdfSharp.Pdf.PdfDocument doc1 = PdfSharp.Pdf.IO.PdfReader.Open(ArchivoPdf, PdfDocumentOpenMode.Import);
                pdf.Add(doc1);

                _log.Info("Se pasara a copiar paginas");

                CopiarPaginas(pdf, outPdf, documentos);

                foreach (var p in pdf)
                {
                    p.Close();
                }

                _log.Info("Se termino de procesar");
                File.Delete(ArchivoPdf);

                outPdf.Options.FlateEncodeMode = PdfFlateEncodeMode.BestCompression;
                outPdf.Options.UseFlateDecoderForJpegImages = PdfUseFlateDecoderForJpegImages.Automatic;
                outPdf.Options.NoCompression = false;
                outPdf.Options.CompressContentStreams = true;
                _log.Info("se guarda PDF");
                outPdf.Save(Archivo);
                outPdf.Close();
                Directory.CreateDirectory(PendientesRTF);
                File.Move(ArchivoAUX, PendientesRTF + "\\" + ArchivoSinRuta.Split('.')[0] + ".rtf");
                #endregion

                #region Envio a revisor
                _log.Info("Se realiza el proceso para enviar al Revisor");
                var estatus = _DocumentosAccess.getEstatus();
                int estPendiente = 0;
                int estFirma = 0;
                int estPrioridad = 0;

                for (int i = 0; i < estatus.Count; i++)
                {
                    switch (estatus[i].nivel)
                    {
                        case "P": estPendiente = estatus[i].idNivel; break;
                        case "F": estFirma = estatus[i].idNivel; break;
                        case "C": estPrioridad = estatus[i].idNivel; break;
                    }
                }

                _log.Info("incia validacion de a que usuario se asigna la poliza");
                //entra si es con aprobacion y sin firma o con aprobacion con firma
                if (documentortf.llevaAprobacion == 1 & documentortf.llevaFirma == 0 || documentortf.llevaAprobacion == 1 & documentortf.llevaFirma == 1)
                {
                    _log.Info("obtiene ADMINPD");
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("se asigna la poliza al usuario establecido en la regla por que si lleva aprobacion");

                    foreach (var c in correos)
                    {

                        if (c.SE_MAIL != null)
                        {
                            var aprob = _DocumentosAccess.SetAprobacion(datos.idPoliza, c.IDUSUARIO, estPendiente, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, _Asignada, _Emitida);


                            _DocumentosAccess.SetBitacora(datos.idPoliza, Pendientes, estPendiente, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, c.IDUSUARIO);


                            _log.Info("valida si es una poliza o varias las que se enviaran en correo ");
                            ///SI ES UNA POLIZA MANDA CORREO con documento
                            if (contadorLote.contadorPolizas == 0)
                            {
                                System.IO.FileStream stream = File.Open(Archivo, FileMode.Open);
                                _CorreoLogic.Enviar(c.SE_MAIL, stream, ArchivoSinRuta, "Tiene la siguiente póliza en espera de aprobación.");
                                stream.Close();
                            }
                            ///SI YA SON DOS MANDA CORREO CON UN MENSAJE DE QUE TIENES UN LOTE PENDIENTE POR APROBAR
                            else if (contadorLote.contadorPolizas == 1)
                            {
                                _CorreoLogic.Enviar(c.SE_MAIL, null, "", "Tienes el lote '" + datos.lote + "' de pólizas en espera de aprobación.");

                            }

                        }
                    }

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());


                    _log.Info("se movera el archivo a " + Pendientes);
                    File.Move(Archivo, Pendientes + "\\" + ArchivoSinRuta);
                    datos.rutaDirectorio = Pendientes + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;


                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;

                        _log.Info("se insertan datos en info usuarios externos 1 - lote:" + datos.lote + " Usuario" + datos.usuarios[i] + "Archivo" + ArchivoSinRuta.Trim().Replace(".pdf", ""));
                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }

                }

                //no pasa por ell flujo de aprobacion
                else if (documentortf.llevaAprobacion == 0 & documentortf.llevaFirma == 1)
                { /// Lleva firma digital estFirma estatus 5
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("sin aprobacion pero con firma");
                    _log.Info("inserta a SetSinAprobacion sin aprobacion pero con firma");
                    var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, estFirma, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, _Asignada, _Emitida);
                    _log.Info("inserta a Bitacora");
                    _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, estFirma, ArchivoSinRuta, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                    datos.nombrepdf = Archivo.Split('\\')[Archivo.Split('\\').Length - 1];
                    _log.Info("mueve el archivo a Prioridad");
                    _log.Info("Ruta origen: " + Archivo);
                    _log.Info("Ruta destino: " + Prioridad + "\\" + datos.nombrepdf);
                    File.Move(Archivo, Prioridad + "/" + ArchivoSinRuta);
                    _log.Info("Se movió el archivo PDF correctamente");

                    datos.rutaDirectorio = Prioridad + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;

                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;
                        _log.Info("strDNIAsegurado. " + strDNIAsegurado);
                        _log.Info("se insertan datos en info usuarios externos");

                        _log.Info("se insertan datos en info usuarios externos 2 - lote:" + datos.lote + " Usuario" + datos.usuarios[i] + "Archivo" + ArchivoSinRuta.Trim().Replace(".pdf", ""));
                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }
                }

                /// NO Lleva firma digital
                else if (documentortf.llevaAprobacion == 0 & documentortf.firma == 0)
                {
                    datos.nombrepdf = ArchivoSinRuta;
                    _log.Info("sin aprobacion y sin  firma");
                    ParametrosCargaDocumentoExterno iduser = _DocumentosAccess.GetIdUsere("ADMINPD");
                    _log.Info("inserta a SetSinAprobacion ");
                    var aprob = _DocumentosAccess.SetSinAprobacion(datos.idPoliza, iduser.iduser, estPrioridad, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, _Emitida);
                    _log.Info("inserta a Bitacora ");
                    _DocumentosAccess.SetSinAprobacionBitacora(datos.idPoliza, Prioridad, estPrioridad, datos.nombrepdf, pd_poliza.IDGENERICO, iduser.iduser, iduser.iduser);

                    //Cifrado de PDF
                    CifrarPDF(Archivo, strDNIAsegurado, datos.idPoliza.ToString(), datos.idCertificado.ToString());

                    datos.nombrepdf = Archivo.Split('\\')[Archivo.Split('\\').Length - 1];
                    _log.Info("mueve el archivo a Prioridades");
                    _log.Info("Ruta origen: " + Archivo);
                    _log.Info("Ruta destino: " + Prioridad + "\\" + datos.nombrepdf);
                    File.Move(Archivo, Prioridad + "/" + ArchivoSinRuta);
                    _log.Info("Se movió el archivo PDF correctamente");

                    datos.rutaDirectorio = Prioridad + "/";
                    datos.documentos[0].Nombre = ArchivoSinRuta.Replace(".pdf", "");
                    datos.documentos[0].SumaAsegurada = "";
                    datos.idRamo = _DocumentosAccess.getRamoDoc(datosPlantilla.idDocumento).NBRANCH;
                    datos.idProducto = datosPlantilla.idProducto;

                    for (int i = 0; i < datos.usuarios.Count; i++)
                    {
                        Documentos polizaDoc = new Documentos();
                        polizaDoc.nombre = ArchivoSinRuta;
                        datos.usuarios[i].Documentos = new List<Documentos>();
                        datos.usuarios[i].Documentos.Add(polizaDoc);
                        datos.usuarios[i].DNI = strDNIAsegurado;
                        _log.Info("se insertan datos en info usuarios externos 3 - lote:" + datos.lote + " Usuario" + datos.usuarios[i] + "Archivo" + ArchivoSinRuta.Trim().Replace(".pdf", ""));

                        _DocumentosAccess.insertUsuarios(datos.lote, datos.usuarios[i], ArchivoSinRuta.Trim().Replace(".pdf", "") + ".pdf" + ";");
                    }
                }
                #endregion            
            }
            catch (Exception ex)
            {
                _log.Info("Error: " + ex.Message);
                _log.Info("Se eliminaran los archivos ");

                if (File.Exists(ArchivoAUX))
                {
                    File.Delete(ArchivoAUX);
                }
                if (File.Exists(ArchivoRtf))
                {
                    File.Delete(ArchivoRtf);
                }


                throw new Exception(ex.Message);
            }
            finally
            {
                _log.Info("Finaliza - GeneradorCertificadoTablaIntermedia:");
            }
        }

    }
}