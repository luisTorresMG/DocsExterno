using Oracle.ManagedDataAccess.Client;
using Oracle.ManagedDataAccess.Types;
using PD.Repository;
using PD_WebService.Entities;
using PD_WebService.Util;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Runtime.ConstrainedExecution;
using System.Text;
using System.Threading.Tasks;
namespace PD_WebService.DataAccess
{

    public class CargaDocumentoExternoDataAccess
    {



        /// <summary>
        /// Obtiene las secciones asignadas a un documento.
        /// </summary>
        /// <param name="idDocumento">IDDOCUMENTO</param>
        /// <returns>Lista de Secciones.</returns>
        public List<Secciones> GetSeccionesById(int idDocumento)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":psIdDocumento", OracleDbType.Int32, idDocumento, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorSec", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Secciones>.CallStoredProcedure(StoredProcedures.PD_SP_GETSECCIONESBYID, parameters, x => new Secciones
                {
                    idSeccion = x.GetInt32(0),
                    nombreSeccion = x.GetString(1),
                    contenido = x.GetString(2),
                    idDocumento = x.GetInt32(3)
                }).ToList();
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene una listra de polizas.
        /// </summary>
        /// <param name="idPoliza">NPOLICY</param>
        /// <returns>Lista de polizas.</returns>
        public IEnumerable<Policy> GetPolizas(Int64 idPoliza)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.PD_SP_GETPOLIZAS, parameters, x => new Policy
                {
                    SCERTYPE = x.GetString(0),
                    NBRANCH = x.GetInt32(1),
                    NPRODUCT = x.GetInt32(2),
                    NPOLICY = x.GetInt64(3),
                    SCLIENT = x.GetString(4),
                    NCAPITAL = x.GetDouble(5),
                    NPREMIUM = x.GetDouble(6),
                    DISSUEDAT = x.GetString(7),
                    DEXPIRDAT = x.GetString(8)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene una sola poliza.
        /// </summary>
        /// <param name="idPoliza">NPOLICY</param>
        /// <returns>Policy</returns>
        public Policy GetPoliza(Int64 idPoliza)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.PD_SP_GETPOLIZAS, parameters, x => new Policy
                {
                    SCERTYPE = x.GetString(0),
                    NBRANCH = x.GetInt32(1),
                    NPRODUCT = x.GetInt32(2),
                    NPOLICY = Convert.ToInt64(x.GetString(3)),
                    SCLIENT = x.GetString(4),
                    NCAPITAL = x.GetDouble(5),
                    NPREMIUM = x.GetDouble(6),
                    DISSUEDAT = x.GetString(7),
                    DEXPIRDAT = x.GetString(8)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene un certificado.
        /// </summary>
        /// <param name="poliza">NPOLICY</param>
        /// <param name="idCertificado">NCERTIF</param>
        /// <returns>Policy(Similar a poliza)</returns>
        public Policy GetCertificado(Int64 poliza, Int64 idCertificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, poliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, idCertificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.SP_GETCERTIFICADO, parameters, x => new Policy
                {
                    SCERTYPE = x.GetString(0),
                    NBRANCH = x.GetInt32(1),
                    NPRODUCT = x.GetInt32(2),
                    NPOLICY = Convert.ToInt64(x.GetString(3)),
                    SCLIENT = x.GetString(4),
                    NCAPITAL = x.GetDouble(5),
                    NPREMIUM = x.GetDouble(6),
                    DISSUEDAT = x.GetString(7),//FECHA INICIO
                    DEXPIRDAT = x.GetString(8),//FECHA FINAL
                    NCERTIF = x.GetInt64(9),
                    prima = x.GetDouble(10),
                    primaIGV = x.GetDouble(11)

                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene una lista de polizas a partir de fecha inicio y fecha fin.
        /// </summary>
        /// <param name="fechaInicio">Fecha de inicio.</param>
        /// <param name="fechaFin">FEcha de termino.</param>
        /// <returns>Lista de Policy</returns>
        public IEnumerable<Policy> GetPolizas(DateTime fechaInicio, DateTime fechaFin)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":fecInicio", OracleDbType.TimeStamp, fechaInicio, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":fecfin", OracleDbType.TimeStamp, fechaFin, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.PD_SP_GETPOLIZAS, parameters, x => new Policy
                {
                    SCERTYPE = x.GetString(0),
                    NBRANCH = x.GetInt32(1),
                    NPRODUCT = x.GetInt32(2),
                    NPOLICY = x.GetInt64(3),
                    SCLIENT = x.GetString(4),
                    NCAPITAL = x.GetDouble(5)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene los datos de un cliente.
        /// </summary>
        /// <param name="sclient">SCLIENT</param>
        /// <returns>Client</returns>
        public Client GetDataClient(string sclient)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":p_scliente", OracleDbType.Varchar2, sclient, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorOP", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Client>.CallStoredProcedure(StoredProcedures.PD_SP_GETCLIENTE, parameters, x => new Client
                {
                    SCient = x.GetString(0),
                    SClieName = x.GetString(1),
                    SFirstName = x.GetString(2),
                    SLastName = x.GetString(3),
                    SLastName2 = x.GetString(4),
                    DBIRTHDAT = x.GetString(5),
                    SSEXCLIEN = x.GetString(6),
                    SCUIT = x.GetString(7)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        /// <summary>
        /// Obtiene el sexo del destinatario.
        /// </summary>
        /// <param name="dni">SCLIENT</param>
        /// <returns>Client</returns>
        public Client GetDataDestinatario(string dni)
        {   
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":p_dni", OracleDbType.Varchar2, dni.Trim(), ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorOP", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Client>.CallStoredProcedure(StoredProcedures.SP_GETDESTINATARIO, parameters, x => new Client
                {
                    
                    SSEXCLIEN = x.GetString(0)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Inserta el registro en la tabla PD_APROBACIONES
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="idUsuario"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Aprobacion</returns>
        public Aprobacion SetAprobacion(Int64 idPoliza, int idUsuario, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int _Emitida)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuario", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArchivo", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuarioCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":asignada", OracleDbType.Int32, 1, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":emitidaVal", OracleDbType.Int32, _Emitida, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Aprobacion>.CallStoredProcedure(StoredProcedures.SP_POLIZAALTA, parameters, x => new Aprobacion
                {
                    IDAPROBACIONPOLIZA = x.GetInt32(0),
                    IDPOLIZA = x.GetInt64(1),
                    IDUSUARIO = x.GetInt32(2),
                    IDCATESTATUS = x.GetInt32(3),
                    NOMBREARCHIVO = x.GetString(4)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Inserta el registro en la tabla PD_APROBACIONES
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="idUsuario"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Aprobacion</returns>
        public Aprobacion SetAprobacion(Int64 idPoliza, int idUsuario, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int _Asignada, int _Emitida)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPol", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUs", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArch", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":asig", OracleDbType.Int32, _Asignada, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":emitidaVal", OracleDbType.Int32, _Emitida, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Aprobacion>.CallStoredProcedure(StoredProcedures.SP_POLIZAALTA, parameters, x => new Aprobacion
                {
                    IDAPROBACIONPOLIZA = x.IsDBNull(0) ? 0 : x.GetInt32(0),
                    IDPOLIZA = x.IsDBNull(1) ? 0 : x.GetInt64(1),
                    IDUSUARIO = x.IsDBNull(2) ? 0 : x.GetInt32(2),
                    IDCATESTATUS = x.IsDBNull(3) ? 0 : x.GetInt32(3),
                    NOMBREARCHIVO = x.IsDBNull(4) ? "" : x.GetString(4)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Inserta el registro en la tabla PD_APROBACIONES
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="idUsuario"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Aprobacion</returns>
        public Aprobacion SetSinAprobacion(Int64 idPoliza, int idUsuario, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int _Asignada, int _Emitida)

        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuario", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArchivo", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuarioCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":asignada", OracleDbType.Int32, _Asignada, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":emitidaVal", OracleDbType.Int32, _Emitida, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Aprobacion>.CallStoredProcedure(StoredProcedures.SP_SINAPROBPOLIZAALTA, parameters, x => new Aprobacion
                {
                    IDAPROBACIONPOLIZA = x.GetInt32(0),
                    IDPOLIZA = x.GetInt64(1),
                    IDUSUARIO = x.GetInt32(2),
                    IDCATESTATUS = x.GetInt32(3),
                    NOMBREARCHIVO = x.GetString(4)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Inserta de la tabla de registro de movimientos de polizas PD_BITACORAPOLIZAS
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="ruta"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Bitacora</returns>
        public Bitacora SetBitacora(Int64 idPoliza, string ruta, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int idUsuario)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":ruta", OracleDbType.Varchar2, ruta, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArchivo", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuarioCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuario", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Bitacora>.CallStoredProcedure(StoredProcedures.SP_BITACORAALTA, parameters, x => new Bitacora
                {
                    IDBITACORAPOLIZA = x.GetInt32(0),
                    FECHA = x.GetDateTime(1),
                    RUTADOCUMENTO = x.GetString(2),
                    IDCATESTATUS = x.GetInt32(3),
                    IDPOLIZA = x.GetInt64(4),
                    NOMBREARCHIVO = x.GetString(5)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Inserta una poliza en la tabla PD_POLIZAS
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="firma"></param>
        /// <param name="ramo"></param>
        /// <param name="suma"></param>
        /// <param name="producto"></param>
        /// <param name="fecha"></param>
        /// <param name="contratante"></param>
        /// <param name="asegurado"></param>
        /// <returns>Polizas con IDGENERICO</returns>
        public Polizas SetPoliza(Int64 idPoliza, int firma, int ramo, double suma, int producto, DateTime fecha, string contratante, string asegurado, string lote, int idTipoDocumento, int idRegla, int idDocumento, Int64 idcertificado, string psGeneraSaludo)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":firma", OracleDbType.Int32, firma, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":ramo", OracleDbType.Int32, ramo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":suma", OracleDbType.Double, suma, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":producto", OracleDbType.Int32, producto, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":fecha", OracleDbType.Date, fecha, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":contratante", OracleDbType.Varchar2, contratante, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":asegurado", OracleDbType.Varchar2, asegurado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":lote", OracleDbType.Varchar2, lote, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idTipoDoc", OracleDbType.Int32, idTipoDocumento, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idRegla", OracleDbType.Int32, idRegla, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idrtf", OracleDbType.Int32, idDocumento, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idcertificado", OracleDbType.Int64, idcertificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":psGeneraSaludo", OracleDbType.Varchar2, psGeneraSaludo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Polizas>.CallStoredProcedure(StoredProcedures.SP_POLIZA_EXTERNO, parameters, x => new Polizas
                {
                    IdPoliza = x.GetInt64(0),
                    Firmadigital = x.GetInt32(1),
                    IDGENERICO = x.GetInt32(9)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public Boolean Update(string idcliente, double primacertificado, string polifecemision, string polifecvig,
             string moneda_corto, string ruc, string dir, string nom, string sex, string correo, string tel, string nac, string dir2, double prima_poliza, string certfecem, string certfecvig, int idtipodoc, int idgen, int idMoneda)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();

                parameters.Add(new OracleParameter(":idcliente", OracleDbType.NVarchar2, idcliente, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":primacertificado", OracleDbType.Double, primacertificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":polifecemision", OracleDbType.Varchar2, polifecemision, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":polifecvig", OracleDbType.Varchar2, polifecvig, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":moneda_corto", OracleDbType.NVarchar2, moneda_corto, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":ruc", OracleDbType.NVarchar2, ruc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":dir", OracleDbType.NVarchar2, dir, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nom", OracleDbType.NVarchar2, nom, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":sex", OracleDbType.NVarchar2, sex, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":correo", OracleDbType.NVarchar2, correo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":tel", OracleDbType.NVarchar2, tel, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nac", OracleDbType.NVarchar2, nac, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":dir2", OracleDbType.NVarchar2, dir2, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":prima_poliza", OracleDbType.Double, prima_poliza, ParameterDirection.Input));

                if (certfecem != "-")
                {
                    parameters.Add(new OracleParameter(":certfecem", OracleDbType.NVarchar2, certfecem, ParameterDirection.Input));
                }
                else
                {
                    parameters.Add(new OracleParameter(":certfecem", OracleDbType.NVarchar2, null, ParameterDirection.Input));
                }

                if (certfecvig != "-")
                {
                    parameters.Add(new OracleParameter(":certfecvig", OracleDbType.NVarchar2, certfecvig, ParameterDirection.Input));
                }
                else
                {
                    parameters.Add(new OracleParameter(":certfecvig", OracleDbType.NVarchar2, null, ParameterDirection.Input));
                }
                parameters.Add(new OracleParameter(":idtipodoc", OracleDbType.Int32, idtipodoc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idgen", OracleDbType.Int32, idgen, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idMoneda", OracleDbType.Int32, idMoneda, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));
                Oracle<Boolean>.CallStoredProcedure(StoredProcedures.SP_ActPoliza, parameters, x => new Boolean
                {

                }).FirstOrDefault();
                return true;
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }

        }

        /// <summary>
        /// Obtiene los parametros de busqueda de datos de la tabla PD_GENERALES
        /// </summary>
        /// <returns>Lista de Generales</returns>
        public List<Generales> GetGenerales()
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Generales>.CallStoredProcedure(StoredProcedures.SP_GETGENERALES, parameters, x => new Generales
                {
                    IDGENERAL = x.GetString(0),
                    NOMBTABLA = x.GetString(1),
                    NOMCOLUMN = x.GetString(2),
                    NOMALIAS = x.GetString(3),
                    ESTATUS = x.GetInt32(4),
                    DESCRIPCION = x.GetString(5),
                    TIPO = x.GetInt32(6)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene las direcciones de un cliente.
        /// </summary>
        /// <param name="cliente"></param>
        /// <returns>Lista de Address</returns>
        public List<Address> GetAddress(string cliente)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":cliente", OracleDbType.Varchar2, cliente, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Address>.CallStoredProcedure(StoredProcedures.SP_GETADDRESS, parameters, x => new Address
                {
                    SE_MAIL = x.IsDBNull(0) ? "-" : x.GetString(0),
                    SSTREET = x.IsDBNull(1) ? "-" : x.GetString(1),
                    SSTREET1 = x.IsDBNull(2) ? "-" : x.GetString(2),
                    SKEYADDRESS = x.IsDBNull(0) ? "-" : x.GetString(3)
                }).ToList();
            }



            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public ParametrosCargaDocumentoExterno GetDatosDoc(string nom)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":nom", OracleDbType.Varchar2, nom, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorCo", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<ParametrosCargaDocumentoExterno>.CallStoredProcedure(StoredProcedures.SP_GETDATOSDOC, parameters, x => new ParametrosCargaDocumentoExterno
                {
                    idDocumento = x.GetInt32(0),
                    idProducto = x.GetInt32(1),
                    idTipoDocumento = x.GetInt32(2),
                    firma = x.GetInt32(3),
                    aprobacion = x.GetInt32(4),
                    idMoneda = x.GetInt32(5),
                    idRamo = x.GetInt32(6),
                    generaSaludo = x.GetString(7),
                    idTipoConsulta = x.GetInt32(8),
                    idTipoAccion = x.GetInt32(9)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene una lista de los números telefonicos por direccion del cliente(s).
        /// </summary>
        /// <param name="keyaddress"></param>
        /// <returns>Lista de Phones</returns>
        public IEnumerable<PHONE> GetPhones(string keyaddress)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":keyaddress", OracleDbType.Char, keyaddress, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorPhone", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<PHONE>.CallStoredProcedure(StoredProcedures.SP_GETPHONE, parameters, x => new PHONE
                {
                    SPHONE = x.GetString(0)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene la moneda del certificado.
        /// </summary>
        /// <param name="poliza">NPOLICY</param>
        /// <param name="certificado">NCERTIF</param>
        /// <returns>Moneda</returns>
        public Moneda GetMoneda(Int64 poliza, Int64 certificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, poliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Moneda>.CallStoredProcedure(StoredProcedures.SP_GETMONEDA, parameters, x => new Moneda
                {
                    SDESCRIPT = x.GetString(0),
                    SSHORT_DES = x.GetString(1),
                    NCODIGINT = x.GetInt32(2)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene los beneficiarios en la poliza y certificado buscado.
        /// </summary>
        /// <param name="poliza"></param>
        /// <param name="certificado"></param>
        /// <returns>Lista de Beneficiarios</returns>
        public IEnumerable<Beneficiarios> GetBeneficiarios(Int64 poliza, Int64 certificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, poliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorBen", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Beneficiarios>.CallStoredProcedure(StoredProcedures.SP_BENEFICIARIO, parameters, x => new Beneficiarios
                {
                    SCLIENT = x.GetString(0)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }


        public reglaAprobacion GetRegla(double monto, Int32 moneda)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":monto", OracleDbType.Double, monto, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":moneda", OracleDbType.Int32, moneda, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorCo", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<reglaAprobacion>.CallStoredProcedure(StoredProcedures.SP_REGLA, parameters, x => new reglaAprobacion
                {
                    idRegla = x.GetInt32(0)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public life GetPrimas(Int64 poliza, Int64 certificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();

                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, poliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<life>.CallStoredProcedure(StoredProcedures.SP_PRIMAS, parameters, x => new life
                {
                    prima = x.GetDouble(0),
                    primaIGV = x.GetDouble(1),
                    DSTARTDATE = x.GetString(2),
                    DEXPIRDAT = x.GetString(3)

                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public rolesUsuario GetRoles(Int64 poliza, Int64 certificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();

                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, poliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<rolesUsuario>.CallStoredProcedure(StoredProcedures.SP_GETROLES, parameters, x => new rolesUsuario
                {
                    SCLIENT = x.GetString(0)

                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public ParametrosCargaDocumentoExterno GetIdUsere(string idusere)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();

                parameters.Add(new OracleParameter(":idusere", OracleDbType.Varchar2, idusere, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorCo", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<ParametrosCargaDocumentoExterno>.CallStoredProcedure(StoredProcedures.SP_GETIDUSUARIOEXTERNO, parameters, x => new ParametrosCargaDocumentoExterno
                {
                    iduser = x.GetInt32(0)

                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        /// <summary>
        /// Obtiene los correos de los revisores para asignar la poliza
        /// </summary>
        /// <param name="monto"></param>
        /// <returns></returns>
        public List<Correos> SP_CORREOSREVISOR(double monto, int moneda)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":monto", OracleDbType.Double, monto, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":moneda", OracleDbType.Int32, moneda, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorCo", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Correos>.CallStoredProcedure(StoredProcedures.SP_CORREOSREVISOR, parameters, x => new Correos
                {
                    IDUSUARIO = x.GetInt32(0),
                    SE_MAIL = x.GetString(1),
                    idDTL = x.GetInt32(2),
                    idNivel = x.GetInt32(3)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        public int getNuevoLote()
        {
            try
            {
                ParametrosGenerador lote = new ParametrosGenerador();
                var res = 1;
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter("cursorRet", OracleDbType.RefCursor, null, ParameterDirection.Output));

                lote = Oracle<ParametrosGenerador>.CallStoredProcedure(StoredProcedures.SP_NUEVO_LOTE, parameters, x => new ParametrosGenerador
                {
                    lote = Convert.ToString(x.IsDBNull(0) ? 0 : x.GetInt32(0))
                }).FirstOrDefault();
                if (lote != null)
                {
                    res = Convert.ToInt32(lote.lote) + 1;
                }
                return res;
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }
        public void insertUsuarios(string lote, Usuario usuario, string documentos)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":pLote", OracleDbType.Varchar2, lote, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":pNombre", OracleDbType.Varchar2, usuario.Nombre, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":pApellido", OracleDbType.Varchar2, usuario.Apellido, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":pCorreo", OracleDbType.Varchar2, usuario.Correo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":pDNI", OracleDbType.Varchar2, usuario.DNI, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":pDocumentos", OracleDbType.Varchar2, documentos, ParameterDirection.Input));

                Oracle<ParametrosCargaDocumentoExterno>.CallStoredProcedure(StoredProcedures.SP_INSERTUSEXTERNO, parameters, x => new ParametrosCargaDocumentoExterno
                {
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public List<Policy> getProductos(int idDoc)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":IDDOC", OracleDbType.Int32, idDoc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":cursorRet", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.SP_GETPRODUCTOSRAMODOC, parameters, x => new Policy
                {
                    NPRODUCT = x.GetInt32(0)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        public Policy getRamoDoc(int idDoc)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":IDDOC", OracleDbType.Int32, idDoc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":cursorRet", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.SP_GETRAMODOC, parameters, x => new Policy
                {
                    NBRANCH = x.GetInt32(0)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        /// <summary>
        /// Inserta el registro en la tabla PD_APROBACIONES
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="idUsuario"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Aprobacion</returns>
        public Aprobacion SetSinAprobacion(Int64 idPoliza, int idUsuario, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int _Emitida)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuario", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArchivo", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuarioCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":asignada", OracleDbType.Int32, 1, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":emitidaVal", OracleDbType.Int32, _Emitida, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Aprobacion>.CallStoredProcedure(StoredProcedures.SP_SINAPROBPOLIZAALTA, parameters, x => new Aprobacion
                {
                    IDAPROBACIONPOLIZA = x.GetInt32(0),
                    IDPOLIZA = x.GetInt64(1),
                    IDUSUARIO = x.GetInt32(2),
                    IDCATESTATUS = x.GetInt32(3),
                    NOMBREARCHIVO = x.GetString(4)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        /// <summary>
        /// Inserta de la tabla de registro de movimientos de polizas PD_BITACORAPOLIZAS
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="ruta"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Bitacora</returns>
        public Bitacora SetSinAprobacionBitacora(Int64 idPoliza, string ruta, int estatus, string nombreArchivo, int idGenerico, int idUsuarioCreador, int idUsuario)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":ruta", OracleDbType.Varchar2, ruta, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":nombreArchivo", OracleDbType.Varchar2, nombreArchivo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":estatus", OracleDbType.Int32, estatus, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idGenerico", OracleDbType.Int32, idGenerico, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuarioCreador", OracleDbType.Int32, idUsuarioCreador, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idUsuario", OracleDbType.Int32, idUsuario, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Bitacora>.CallStoredProcedure(StoredProcedures.SP_SINAPROBITACORAALTA, parameters, x => new Bitacora
                {
                    IDBITACORAPOLIZA = x.GetInt32(0),
                    FECHA = x.GetDateTime(1),
                    RUTADOCUMENTO = x.GetString(2),
                    IDCATESTATUS = x.GetInt32(3),
                    IDPOLIZA = x.GetInt64(4),
                    NOMBREARCHIVO = x.GetString(5)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public void deleteRevisores(ParametrosCargaDocumentoExterno datos)
        {
            try
            {//(idLote varchar2, ruta varchar2, polizaid number, nombrearch varchar2, tblgenericaid number, idCreador number)
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter("psLote", OracleDbType.Varchar2, datos.lote, ParameterDirection.Input));
                parameters.Add(new OracleParameter("psPolizaid", OracleDbType.Int64, datos.idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter("psNombreArch", OracleDbType.Varchar2, datos.nombrepdf, ParameterDirection.Input));

                Oracle<Bitacora>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_DeletePolizasError", parameters, x => new Bitacora
                {
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        public IEnumerable<ParametrosCargaDocumentoExterno> getNombrearchivoPDF(ParametrosCargaDocumentoExterno datos)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter("psLote", OracleDbType.Varchar2, datos.lote, ParameterDirection.Input));
                parameters.Add(new OracleParameter("psPolizaid", OracleDbType.Int64, datos.idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter("psNombreArch", OracleDbType.Varchar2, datos.nombrepdf, ParameterDirection.Input));
                parameters.Add(new OracleParameter("refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<ParametrosCargaDocumentoExterno>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_getNombrearchivoPDF", parameters, x => new ParametrosCargaDocumentoExterno
                {
                    nombreArchivoEliminar = x.GetString(0)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public List<ParrafoCobertura> GetParrafosCoberturas(int idRamo, string codTipoDoc)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":ramo", OracleDbType.Int32, idRamo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":doc", OracleDbType.Varchar2, codTipoDoc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":cursorRet", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<ParrafoCobertura>.CallStoredProcedure(StoredProcedures.SP_GETPARRAFOSCOBERTURAS, parameters, x => new ParrafoCobertura
                {
                    id_parrafocobertuta = x.IsDBNull(0) ? "" : x.GetString(0),
                    seccionOrigen = x.IsDBNull(1) ? "" : x.GetString(1),
                    seccionDestino = x.IsDBNull(2) ? "" : x.GetString(2)
                }).ToList();
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }

        public Documentos getDocumento(string idDocumento)
        {
            try
            {
                //  sAsegurada in decimal,refCursor OUT SYS_REFCURSOR)
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter("idDoc", OracleDbType.Int32, Convert.ToInt32(idDocumento), ParameterDirection.Input));
                parameters.Add(new OracleParameter("refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Documentos>.CallStoredProcedure(StoredProcedures.SP_GETDOCUMENTO, parameters, x => new Documentos
                {

                    tipoDocumento = x.IsDBNull(0) ? "" : x.GetString(0),
                    llevaAprobacion = x.GetInt32(1),
                    llevaFirma = x.GetInt32(2)
                }).FirstOrDefault();

            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }

        public ContadorPorLote GetcontadorLote(string lote)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":psLote", OracleDbType.Varchar2, lote, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<ContadorPorLote>.CallStoredProcedure(StoredProcedures.SP_GETCONTADORLOTE, parameters, x => new ContadorPorLote
                {
                    contadorPolizas = x.GetInt32(0)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene los correos de los revisores para asignar la poliza
        /// </summary>Int64
        /// <param name="monto"></param>
        /// <returns></returns>
        public List<Correos> SP_CORREOSREVISORGENNORMAL(double monto, string poliza, Int64 certificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":monto", OracleDbType.Double, monto, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, Convert.ToInt64(poliza), ParameterDirection.Input));
                parameters.Add(new OracleParameter(":idCertificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorCo", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Correos>.CallStoredProcedure(StoredProcedures.SP_CORREOSREVISORGENNORMAL, parameters, x => new Correos
                {
                    IDUSUARIO = x.IsDBNull(0) ? 0 : x.GetInt32(0),
                    SE_MAIL = x.IsDBNull(1) ? "" : x.GetString(1),
                    idDTL = x.IsDBNull(2) ? 0 : x.GetInt32(2),
                    idNivel = x.IsDBNull(3) ? 0 : x.GetInt32(3)
                }).ToList();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public List<Entities.Estatus> getEstatus()
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter("refCursorCo", OracleDbType.RefCursor, ParameterDirection.Output));

                return Oracle<Entities.Estatus>.CallStoredProcedure(StoredProcedures.SP_GET_Estatus, parameters, x => new Entities.Estatus
                {
                    idNivel = x.IsDBNull(0) ? 0 : x.GetInt32(0),
                    nivel = x.IsDBNull(1) ? "" : x.GetString(1)
                }).ToList();
            }
            catch
            {
                throw;
            }
        }

        /// <summary>
        /// Inserta el registro en la tabla PD_APROBACIONES
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="idUsuario"></param>
        /// <param name="estatus"></param>
        /// <param name="nombreArchivo"></param>
        /// <param name="idGenerico"></param>
        /// <returns>Aprobacion</returns>
        public CertificadoCampoFe SolicitudCertificado(Int64 idPoliza, Int64 certificado)

        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":certificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<CertificadoCampoFe>.CallStoredProcedure(StoredProcedures.SP_GETSOLCITUDCERTIFICADO, parameters, x => new CertificadoCampoFe
                {
                    NumeroPoliza = Convert.ToInt64(idPoliza),
                    Certificado = certificado,
                    FechaEmision = x.IsDBNull(0) ? DateTime.MinValue : x.GetDateTime(0),
                    FechaVigencia = x.IsDBNull(1) ? DateTime.MinValue : x.GetDateTime(1),
                    NombreAsegurado = x.IsDBNull(2) ? "" : x.GetString(2),
                    DocumentoAsegurado = x.IsDBNull(3) ? "" : x.GetString(3),
                    EmailAsegurado = x.IsDBNull(4) ? "" : x.GetString(4),
                    FechaNacimientoAsegurado = x.IsDBNull(5) ? DateTime.MinValue : x.GetDateTime(5),
                    EdadAsegurado = x.IsDBNull(6) ? 0 : x.GetInt32(6),
                    DireccionAsegurado = x.IsDBNull(7) ? "" : x.GetString(7),
                    SexoAsegurado = x.IsDBNull(8) ? "" : x.GetString(8),
                    NombreBeneficiario = x.IsDBNull(9) ? "" : x.GetString(9),
                    DocumentoBeneficiario = x.IsDBNull(10) ? "" : x.GetString(10),
                    RelacionBeneficiario = x.IsDBNull(11) ? "" : x.GetString(11),
                    TelefonoAsegurado = x.IsDBNull(12) ? "" : x.GetString(12),
                    TipoDocAsegurado = x.IsDBNull(15) ? "" : x.GetString(15).StartsWith("020") ? "DNI" : "RUC",
                    TipoDocBeneficiario = x.IsDBNull(10) || x.GetString(10) == "" ? "" : x.GetString(16).StartsWith("020") ? "DNI" : "RUC",
                    FechaFinVigencia = x.IsDBNull(17) ? DateTime.MinValue : x.GetDateTime(17),
                    NModulec = x.IsDBNull(18) ? 0 : x.GetInt32(18)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Registra los documentos que son rechazados por pesar mas de 30 mb
        /// </summary>
        /// <param name="nombreDocumento"></param>
        /// <param name="rutaDocumento"></param>
        /// <returns></returns>
        public void RegistrarDocumentoRechazado(string nombreDocumento, string rutaDocumento, Int64 idPoliza, Int64 certificado, string plantilla)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>
                {
                    new OracleParameter("NOMBREDOCUMENTO", OracleDbType.Varchar2, nombreDocumento, ParameterDirection.Input),
                    new OracleParameter("RUTADOCUMENTO", OracleDbType.Varchar2, rutaDocumento, ParameterDirection.Input),
                    new OracleParameter("IDPOLIZA", OracleDbType.Int64, idPoliza, ParameterDirection.Input),
                    new OracleParameter("CERTIFICADO", OracleDbType.Int64, certificado, ParameterDirection.Input),
                    new OracleParameter("PLANTILLA", OracleDbType.Varchar2, plantilla, ParameterDirection.Input)
                };

                Oracle<Bitacora>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_REGISTRARDOCUMENTORECHAZADO", parameters, x => new Bitacora
                {
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        public DocumentoRTF ObtenerDocumentoRTF(string nombreDoc)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>
                {
                    new OracleParameter(":nombreDoc", OracleDbType.Varchar2, nombreDoc, ParameterDirection.Input),
                    new OracleParameter(":refCursor", OracleDbType.RefCursor, ParameterDirection.Output)
                };

                return Oracle<Entities.DocumentoRTF>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_GETDOCPORNOMBRE", parameters, x => new Entities.DocumentoRTF
                {
                    Id = x.IsDBNull(0) ? 0 : x.GetInt32(0),
                    Nombre = x.IsDBNull(1) ? "" : x.GetString(1),
                    Descripcion = x.IsDBNull(2) ? "" : x.GetString(2),
                    Ruta = x.IsDBNull(3) ? "" : x.GetString(3),
                }).FirstOrDefault();
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }


        /// <summary>
        /// obtiene los datos de certificado caja los andes
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <param name="certificado"></param>
        /// <returns>Aprobacion</returns>
        public CertificadoCajaLosAndes getCertificadoTablaIntermedia(Int64 idPoliza, Int64 certificado, string vSCLIENT)

        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":idPoliza", OracleDbType.Int64, idPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":certificado", OracleDbType.Int64, certificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":vSCLIENT", OracleDbType.Varchar2, vSCLIENT, ParameterDirection.Input));

                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<CertificadoCajaLosAndes>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_GET_CERTIFTABLAINTERMEDIA", parameters, x => new CertificadoCajaLosAndes
                {
                    NumeroPoliza = Convert.ToInt64(idPoliza),
                    Certificado = certificado,
                    NombreAsegurado = x.IsDBNull(0) ? "" : x.GetString(0),
                    DireccionAsegurado = x.IsDBNull(1) ? "" : x.GetString(1),
                    SClientAsegurado = x.IsDBNull(2) ? "" : x.GetString(2),
                    DocumentoAsegurado = x.IsDBNull(3) ? "" : x.GetString(3),
                    NombreBeneficiario1 = x.IsDBNull(4) ? "" : x.GetString(4),
                    DireccionBeneficiario1 = x.IsDBNull(5) ? "" : x.GetString(5),
                    RelacionBeneficiario1 = x.IsDBNull(6) ? "" : x.GetString(6),
                    PorcentajeBeneficiario1 = x.IsDBNull(7) ? "" : x.GetString(7),
                    NombreBeneficiario2 = x.IsDBNull(8) ? "" : x.GetString(8),
                    DireccionBeneficiario2 = x.IsDBNull(9) ? "" : x.GetString(9),
                    RelacionBeneficiario2 = x.IsDBNull(10) ? "" : x.GetString(10),
                    PorcentajeBeneficiario2 = x.IsDBNull(11) ? "" : x.GetString(11),
                    PlanCertificado = x.IsDBNull(12) ? "" : x.GetString(12),
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }


        /// <summary>
        /// obtiene la clave para encriptar el pdf
        /// </summary>
        /// <param name="idPoliza"></param>
        /// <returns>string</returns>
        public Client clavePDF(string SCient)

        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":SCient", OracleDbType.Varchar2, SCient, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Client>.CallStoredProcedure("PKG_PD_WEBSERVICE.SP_GET_CLAVEPDF", parameters, x => new Client
                {

                    ClavePDF = x.IsDBNull(0) ? "" : x.GetString(0)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }



        /// <summary>
        /// Obtiene el nombre de la tabla que contiene los datos de la poliza
        /// </summary>
        /// <param name="idPoliza">poliza</param>
        /// <returns>Policy</returns>
        public Policy GetPolizaLosAndes(Int64 psPoliza, Int32 psRamo)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();

                parameters.Add(new OracleParameter(":psRamo", OracleDbType.Int32, psRamo, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":psPoliza", OracleDbType.Int64, psPoliza, ParameterDirection.Input));

                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Policy>.CallStoredProcedure(StoredProcedures.SP_GET_CONFIG_REG_CLIENTES, parameters, x => new Policy
                {
                    Tablaconfigurada = x.GetString(0).Trim(),
                    NBRANCH = x.GetInt32(1)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }

        /// <summary>
        /// Obtiene datos de la poliza
        /// </summary>
        /// <param name="psPoliza">NPOLICY</param>
        /// <param name="PsCertificado">NCERTIF</param>
        public PolizaLosAndes GetCertificadoTablaIntermedia(string psTablaconfigurada, Int64 psPoliza, Int64 PsCertificado)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":psTablaconfigurada", OracleDbType.Varchar2, psTablaconfigurada, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":psPoliza", OracleDbType.Int64, psPoliza, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":PsCertificado", OracleDbType.Int64, PsCertificado, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));
                
                return Oracle<PolizaLosAndes>.CallStoredProcedure(StoredProcedures.SP_GET_CERTIFICADO_LOS_ANDES, parameters, x => new PolizaLosAndes
                {
                    Npolicy = psPoliza,//Convert.ToInt64(x.GetString(0).Trim()),
                    Ncertif = PsCertificado,//Convert.ToInt64(x.GetString(1).Trim()),
                    Siddoc  = x.GetString(2).Trim(),
                    NRole   = "2",//x.GetString(3).Trim(),
                    NCAPITAL = 1, //Convert.ToDouble(x.GetString(4).Trim()),
                    FechaEmision = x.GetString(5).Trim()
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
        /// <summary>
        /// Obtiene los datos de un cliente.
        /// </summary>
        /// <param name="sclient">SCLIENT</param>
        /// <returns>Client</returns>
        public Client GetDataClientCertTablaIntermedia(string psSiddoc)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":psSiddoc", OracleDbType.Varchar2, psSiddoc, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursorOP", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Client>.CallStoredProcedure(StoredProcedures.SP_GETCLIENTE_LOS_ANDES, parameters, x => new Client
                {
                    SCient = x.GetString(0),
                    SClieName = x.GetString(1),
                    SFirstName = x.GetString(2),
                    SLastName = x.GetString(3),
                    SLastName2 = x.GetString(4),
                    DBIRTHDAT = x.GetString(5),
                    SSEXCLIEN = x.GetString(6),
                    SCUIT = x.GetString(7)
                }).FirstOrDefault();
            }
            catch (Exception e)
            {
                throw new Exception(e.Message + ":" + e.StackTrace);
            }
        }
    }
}
