using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_cntr_seal
    {
        public static string get_CNTR_Seal(string sArg_B_REF_No)
        {
            //=====
            string sqlText, sReturn_Result = "";

            //=====
            sqlText = "SELECT * FROM F_OM_CNTR_SEAL WHERE B_REF_NO = " + "'" + sArg_B_REF_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            if (dr.HasRows)
            {
                dr.Read();
                sReturn_Result = dr["CNTR_SEAL_NO"].ToString().Trim();
            }
            dr.Close();

            return sReturn_Result;
        }

        public static string save_CNTR_Seal(string sArg_B_REF_No, string sArg_CNTR_Seal_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_CNTR_SEAL ( B_REF_NO, CNTR_SEAL_NO, W_ID, W_DT " +
                          " ) VALUES ( " +
                          "'" + sArg_B_REF_No + "'" + " , " +
                          "'" + sArg_CNTR_Seal_No + "'" + " , " +
                          "'" + Common.comVarUserID + "'" + " , " +
                          "'" + Common.comVarUserDate + "'" + "   " +
                          " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "INSERT";
        }

        public static string delete_CNTR_Seal(string sArg_B_REF_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "DELETE FROM F_OM_CNTR_SEAL WHERE B_REF_NO = " + "'" + sArg_B_REF_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
