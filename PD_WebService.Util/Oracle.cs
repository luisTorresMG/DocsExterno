using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
//using Oracle.DataAccess.Client;
using System.Configuration;
using Oracle.ManagedDataAccess.Client;
//using System.Data.OracleClient;

namespace PD.Repository
{
    public class Oracle<T>
    {
        /// <summary>
        /// Autor: Omar Figueroa Flores
        /// Fecha de creación: 03/06/2019
        /// Descripción: Realiza la ejecucion de un stored procedureo de una base de datos Oracle.
        /// </summary>
        /// <param name="storedProcedure"> Nombre del procedimiento almacenado </param>
        /// <param name="parameters"> Parámetros requeridos por el procedimiento </param>
        /// <param name="copyRow"> Registros que regresa el procedimiento </param>
        /// <returns> Regresa los registros de base de datos </returns>
        public static IEnumerable<T> CallStoredProcedure(string storedProcedure, List<OracleParameter> parameters, Func<IDataRecord, T> copyRow)
        {
            OracleDataAdapter objAdapter = new OracleDataAdapter();
            DataTable dt = new DataTable();
            OracleCommand objSelectCmd = new OracleCommand();
            objSelectCmd.Connection = conexion();
            objSelectCmd.CommandText = storedProcedure;
            objSelectCmd.CommandType = CommandType.StoredProcedure;

            foreach (IDataParameter parameter in parameters)
            {
                objSelectCmd.Parameters.Add(parameter);
            }

            using (var rdr = objSelectCmd.ExecuteReader())
            {
                while (rdr.Read())
                {
                    yield return copyRow(rdr);
                }
                rdr.Close();
            }

            objSelectCmd.Connection.Close();
        }
        /// <summary>
        /// Autor: Omar Figueroa Flores
        /// Fecha de creación: 03/06/2019
        /// Descripción:  Obtiene la cadena de conexiòn a la base de datos de Protecta
        /// </summary>
        /// <returns> Regresa un OracleConnection con los datos de conexion </returns>
        public static OracleConnection conexion()
        {
            /*string connString = "DATA SOURCE=10.204.3.1:1521/PROD; PERSIST SECURITY INFO=True;USER ID=username; password=password; Pooling=False;";*/
            OracleConnection conn = new OracleConnection();
            conn.ConnectionString = ConfigurationManager.ConnectionStrings["PDConection"].ConnectionString; ;
            try
            {
                conn.Open();
            }
            catch (Exception e)
            {
                conn.Close();
                throw new Exception("No se pudo abrir la conexión.");
            }
            return conn;
        }
        
    }
}
