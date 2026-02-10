using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_donga_srate
    {
        public static SqlDataReader get_OM_DongA_SRate(string sArg_YearMM)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_DONGA_SRATE WHERE S_DATE = " + "'" + sArg_YearMM + "'" + " ORDER BY POL_CODE, POD_CODE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_OM_DongA_SRate(string sArg_YearMM, string sArg_POL_Code, string sArg_POL_Name, string sArg_POD_Code, string sArg_POD_Name,
                                                 string sArg_20ft, string sArg_40ft, string sArg_HQ)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_DONGA_SRATE ( S_DATE, POL_CODE, POL_NAME, POD_CODE, POD_NAME, C20, C40, CHQ, W_ID, W_DT " +
                                " ) VALUES ( " +
                                "'" + sArg_YearMM + "'" + " , " +
                                "'" + sArg_POL_Code + "'" + " , " +
                                "'" + sArg_POL_Name + "'" + " , " +
                                "'" + sArg_POD_Code + "'" + " , " +
                                "'" + sArg_POD_Name + "'" + " , " +
                                "'" + sArg_20ft + "'" + " , " +
                                "'" + sArg_40ft + "'" + " , " +
                                "'" + sArg_HQ + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_OM_DongA_SRate(string sArg_YearMM)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "DELETE FROM F_OM_DONGA_SRATE WHERE S_DATE = " + "'" + sArg_YearMM + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

    }
}
