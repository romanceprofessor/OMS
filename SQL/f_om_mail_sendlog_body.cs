using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_sendlog_body
    {
        public static string save_Mail_Body_Mail_Seq(string sArg_Subject, string sArg_G_Body, string sArg_Body_End, string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_SENDLOG_BODY ( SUBJECT, G_BODY, BODY_END, SEND_NO, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Subject + "'" + " , " +
                        "'" + sArg_G_Body + "'" + " , " +
                        "'" + sArg_Body_End + "'" + " , " +
                        "'" + sArg_Send_No + "'" + " , " +                       
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static SqlDataReader get_Mail_Body_Mail_Seq(string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_SENDLOG_BODY WHERE SEND_NO = '" + sArg_Send_No + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
