using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_sendlog_rate_air_main
    {
        public static string save_Mail_Rate_AIR_Main_Mail_Port_Seq(string sArg_POL_Code, string sARg_POD_Code, string sArg_POL, string sArg_POD, string sArg_Item, string sArg_Remark, string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_SENDLOG_RATE_AIR_MAIN ( POL_CODE, POD_CODE, POL, POD, ITEM, REMARK, SEND_NO, W_ID, W_DT ) VALUES ( " +
                                "'" + sArg_POL_Code + "'" + " , " +
                                "'" + sARg_POD_Code + "'" + " , " +
                                "'" + sArg_POL + "'" + " , " +
                                "'" + sArg_POD + "'" + " , " +
                                "'" + sArg_Item + "'" + " , " +
                                "'" + sArg_Remark + "'" + " , " +
                                "'" + sArg_Send_No + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static SqlDataReader get_Mail_Rate_AIR_Main_Mail_Seq(string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_SENDLOG_RATE_AIR_MAIN WHERE SEND_NO = '" + sArg_Send_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
