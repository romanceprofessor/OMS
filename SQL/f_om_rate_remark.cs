using System;
using System.Text;
using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_rate_remark
    {
        public static SqlDataReader get_Rate_Remark(string sArg_Rate_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_RATE_REMARK WHERE " + "RATE_NUMBER = " + "'" + sArg_Rate_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Rate_Remark(string sArg_Rate_No, string sArg_Remarks)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_RATE_REMARK ( RATE_NUMBER, REMARKS ) VALUES ( " +
                            "'" + sArg_Rate_No + "'" + " , " +
                            "'" + sArg_Remarks + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Rate_Remark(string sArg_Rate_No, string sArg_Remarks)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_RATE_REMARK  SET " +
                            " REMARKS     = '" + sArg_Remarks + "'" +
                            " WHERE " +
                            " RATE_NUMBER = " + "'" + sArg_Rate_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Rate_Remark(string sArg_Rate_No)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_RATE_REMARK WHERE RATE_NUMBER = " + "'" + sArg_Rate_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }


    }
}
