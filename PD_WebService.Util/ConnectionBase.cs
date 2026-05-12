using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.Common;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PD_WebService.Util
{
    public class ConnectionBase
    {

        static string strConexionOracleVTime = null;

        private OracleConnection DataConnectionOracleTIME = new OracleConnection(strConexionOracleVTime);

        public enum enuTypeDataBase
        {
            OracleVTime
        }

        public enum enuTypeExecute
        {
            ExecuteReader
        }

        public static DbParameterCollection ParamsCollectionResult;
        public ConnectionBase()
        {
            ConnectionBase.strConexionOracleVTime = ConfigurationManager.ConnectionStrings["cnxDevOracle"].ConnectionString;
            DataConnectionOracleTIME.ConnectionString = ConnectionBase.strConexionOracleVTime;

        }

        protected DbConnection ConnectionGet(enuTypeDataBase typeDataBase = enuTypeDataBase.OracleVTime)
        {
            DbConnection DataConnection = null;
            switch (typeDataBase)
            {
                //case enuTypeDataBase.Oracle:
                //    DataConnection = DataConnectionOracle;
                //    break;
                case enuTypeDataBase.OracleVTime:
                    DataConnection = DataConnectionOracleTIME;
                    break;
                default:
                    break;
            }
            return DataConnection;
        }

        protected DbDataReader ExecuteByStoredProcedureVT_TRX(string nameStore,
               IEnumerable<DbParameter> parameters = null,
               DbConnection connection = null, DbTransaction trx = null,
               enuTypeDataBase typeDataBase = enuTypeDataBase.OracleVTime,
               enuTypeExecute typeExecute = enuTypeExecute.ExecuteReader)
        {
            DbCommand cmdCommand = connection.CreateCommand();
            cmdCommand.Transaction = trx;
            cmdCommand.Connection = connection;

            cmdCommand.CommandText = nameStore;
            cmdCommand.CommandType = CommandType.StoredProcedure;

            if (parameters != null)
            {
                foreach (DbParameter parameter in parameters)
                {
                    cmdCommand.Parameters.Add(parameter);
                }
            }

            DbDataReader myReader;

            cmdCommand.ExecuteNonQuery();
            ParamsCollectionResult = cmdCommand.Parameters;
            myReader = null;

            return myReader;
        }

        protected DbDataReader ExecuteByStoredProcedureVT(string nameStore,
                IEnumerable<DbParameter> parameters = null,
                enuTypeDataBase typeDataBase = enuTypeDataBase.OracleVTime,
                enuTypeExecute typeExecute = enuTypeExecute.ExecuteReader)
        {
            DbConnection DataConnection = ConnectionGet(typeDataBase);
            DbCommand cmdCommand = DataConnection.CreateCommand();
            cmdCommand.CommandText = nameStore;
            cmdCommand.CommandType = CommandType.StoredProcedure;

            if (parameters != null)
            {
                foreach (DbParameter parameter in parameters)
                {
                    cmdCommand.Parameters.Add(parameter);
                }
            }

            DataConnection.Open();
            DbDataReader myReader;
            if (((cmdCommand.Parameters.Contains("C_TABLE") || IsOracleReader(cmdCommand))) && typeExecute == enuTypeExecute.ExecuteReader)
            {
                myReader = cmdCommand.ExecuteReader(CommandBehavior.CloseConnection);
            }
            else
            {
                cmdCommand.ExecuteNonQuery();
                ParamsCollectionResult = cmdCommand.Parameters;
                cmdCommand.Connection.Close();
                myReader = null;
            }
            return myReader;
        }

        protected DbDataReader ExecuteByStoredProcedureEX(string nameStore,
                IEnumerable<DbParameter> parameters = null,
                enuTypeDataBase typeDataBase = enuTypeDataBase.OracleVTime,
                enuTypeExecute typeExecute = enuTypeExecute.ExecuteReader)
        {
            DbConnection DataConnection = ConnectionGet(typeDataBase);
            DbCommand cmdCommand = DataConnection.CreateCommand();
            cmdCommand.CommandText = nameStore;
            cmdCommand.CommandType = CommandType.StoredProcedure;

            if (parameters != null)
            {
                foreach (DbParameter parameter in parameters)
                {
                    cmdCommand.Parameters.Add(parameter);
                }
            }

            DataConnection.Open();
            DbDataReader myReader;

            cmdCommand.ExecuteNonQuery();
            ParamsCollectionResult = cmdCommand.Parameters;
            cmdCommand.Connection.Close();
            myReader = null;

            return myReader;
        }

        private bool IsOracleReader(DbCommand cmdCommand)
        {
            bool isOracleReader = false;
            foreach (DbParameter item in cmdCommand.Parameters)
            {
                if (item is OracleParameter)
                {
                    if ((item as OracleParameter).OracleDbType == OracleDbType.RefCursor)
                    {
                        isOracleReader = true;
                        break;
                    }
                }
            }
            return isOracleReader;
        }
    }
}
