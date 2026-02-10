using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_sendlog_rate_air_sub
    {
        public static string save_Mail_Rate_AIR_Sub_Mail_Seq(string sArg_Seq, string sArg_Frt_Name, string sArg_MIN, string sArg_N, string sArg_45, string sArg_100, string sArg_300, string sArg_500,
                                                    string sArg_1000, string sArg_FSC, string sArg_Other, string sArg_Routing, string sArg_Validity, string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_SENDLOG_RATE_AIR_SUB ( SEQ, FRT_NAME, MIN, N, F_45, F_100, F_300, F_500, F_1000, FSC, OTHER, ROUTING, VALIDITY, SEND_NO, W_ID) VALUES ( " +
                                "'" + sArg_Seq + "'" + " , " +
                                "'" + sArg_Frt_Name + "'" + " , " +
                                "'" + sArg_MIN + "'" + " , " +
                                "'" + sArg_N + "'" + " , " +
                                "'" + sArg_45 + "'" + " , " +
                                "'" + sArg_100 + "'" + " , " +
                                "'" + sArg_300 + "'" + " , " +
                                "'" + sArg_500 + "'" + " , " +
                                "'" + sArg_1000 + "'" + " , " +
                                "'" + sArg_FSC + "'" + " , " +
                                "'" + sArg_Other + "'" + " , " +
                                "'" + sArg_Routing + "'" + " , " +
                                "'" + sArg_Validity + "'" + " ,  " +
                                "'" + sArg_Send_No + "'" + " ,  " +
                                "'" + Common.comVarUserID + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static SqlDataReader get_Mail_Rate_AIR_Sub_Mail_Seq(string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_SENDLOG_RATE_AIR_SUB WHERE SEND_NO = '" + sArg_Send_No + "' ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
