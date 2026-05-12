using Oracle.ManagedDataAccess.Client;
using Oracle.ManagedDataAccess.Types;
using PD.Repository;
using PD_WebService.Entities;
using PD_WebService.Util;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.DataAccess
{
    public class ParametrosDataAccess
    {
        public List<Parametros> GetAllParameters()
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":pClave", OracleDbType.NVarchar2, null, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Parametros>.CallStoredProcedure(StoredProcedures.PD_Parametros, parameters, x => new Parametros
                {
                    idParametro = x.GetInt32(0),
                    clave = x.GetString(1),
                    parametro = x.GetString(2),
                    descripcion = x.GetString(3),
                    estado = x.GetInt32(4)
                }).ToList();
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }

        public Parametros GetParameterByClave(string clave)
        {
            try
            {
                List<OracleParameter> parameters = new List<OracleParameter>();
                parameters.Add(new OracleParameter(":pClave", OracleDbType.NVarchar2, clave, ParameterDirection.Input));
                parameters.Add(new OracleParameter(":refCursor", OracleDbType.RefCursor, null, ParameterDirection.Output));

                return Oracle<Parametros>.CallStoredProcedure(StoredProcedures.PD_Parametros, parameters, x => new Parametros
                {
                    idParametro = x.GetInt32(0),
                    clave = x.GetString(1),
                    parametro = x.GetString(2),
                    descripcion = x.GetString(3),
                    estado = x.GetInt32(4)
                }).FirstOrDefault();
            }
            catch (Exception ex)
            {
                throw new Exception(ex.Message + ":" + ex.StackTrace);
            }
        }
    }
}
