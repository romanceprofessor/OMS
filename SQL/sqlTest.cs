using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class sqlTest
    {
        public static DataTable dt_Test = new DataTable();

        public static void get_Air_Port()
        {
            string sqlText = null;

            sqlText = "SELECT * FROM F_CO_AIR_PORT ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Test.Clear();
            dt_Test.Load(dr);

        }
        

        public static void Get_TA1()
        {
            string sqlText = null;

            sqlText = "SELECT * FROM TA1";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Test.Clear();
            dt_Test.Load(dr);
        }

        public static void Get_TA1(string sArg_SQLText)
        {
            string sqlText = "";

            sqlText = "SELECT * FROM TA1 WHERE F1 = " + "'" + sArg_SQLText + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Test.Clear();
            dt_Test.Load(dr);
        }

        public static string Save_TA1(string sArg_F1_Data, string sArg_F2_Data, string sArg_F3_Data)
        {
            //=====
            string sSqlText = null;

            //=====
            //sSqlText = "DELETE FROM TA1 WHERE " +
            //             "F1 = " + "'" + sArg_F1_Data + "'";

            //Common.Common.DataReaderExcInsertUpdate(sSqlText);

            //==
            sSqlText = "INSERT INTO TA1 ( F1, F2, F3 " +
                      " ) VALUES ( " +
                      "'" + sArg_F1_Data + "'" + " , " +
                      "'" + sArg_F2_Data + "'" + " , " +
                      "'" + sArg_F3_Data + "'" + " ) ";

             Common.DataReaderExcInsertUpdate(sSqlText);

            return "SAVE";
        }

        public static string Delete_TA1(string sArg_F1_Data)
        {
            //=====
            string sSqlText = null;

            //=====
            sSqlText = "DELETE FROM TA1 WHERE " +
                         "F1 = " + "'" + sArg_F1_Data + "'";

            Common.DataReaderExcInsertUpdate(sSqlText);

            return "DELETE";
        }
    }
}
