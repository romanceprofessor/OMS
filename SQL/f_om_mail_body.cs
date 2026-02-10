using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_body
    {
        public static SqlDataReader get_Mail_Body(string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_BODY WHERE W_ID = '" + Common.comVarUserID + "' ORDER BY MAIL_MEMO";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



        public static SqlDataReader get_Mail_Body_Mail_Seq(string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_BODY WHERE W_ID = '" + Common.comVarUserID + "' ORDER BY MAIL_SEQ DESC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Body_Mail_Seq(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_BODY WHERE MAIL_SEQ = '" + sArg_Mail_Seq + "' AND W_ID = '" + sArg_W_ID + "' ORDER BY MAIL_MEMO";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Body_All(string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_BODY WHERE STOP_FLAG='" + sArg_Type + "' ORDER BY MAIL_MEMO";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Mail_Body(string sArg_Subject, string sArg_G_Body, string sArg_Body_End)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_BODY ( SUBJECT, G_BODY, BODY_END, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Subject + "'" + " , " +
                        "'" + sArg_G_Body + "'" + " , " +
                        "'" + sArg_Body_End + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Mail_Body_Mail_Seq(string sArg_Subject, string sArg_G_Body, string sArg_Body_End, string sArg_Mail_Memo, string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_BODY ( SUBJECT, G_BODY, BODY_END, MAIL_MEMO, MAIL_SEQ, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Subject + "'" + " , " +
                        "'" + sArg_G_Body + "'" + " , " +
                        "'" + sArg_Body_End + "'" + " , " +
                        "'" + sArg_Mail_Memo + "'" + " , " +
                        "'" + sArg_Mail_Seq + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_PTN_Mail_Body()
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_BODY WHERE W_ID = '" + Common.comVarUserID + "'";
                                                        
            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Body_Mail_Seq(string Arg_Mail_Seq)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_BODY WHERE MAIL_SEQ = '" + Arg_Mail_Seq + "' AND W_ID = '" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

     
    }
}
