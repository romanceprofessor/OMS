using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_rate_air_sub
    {
        public static SqlDataReader get_Mail_Rate_AIR_Sub()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_RATE_AIR_SUB WHERE W_ID = '" + Common.comVarUserID + "' ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Rate_AIR_Sub_Mail_Seq(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_RATE_AIR_SUB WHERE MAIL_SEQ = '" + sArg_Mail_Seq + "' AND W_ID = '" + sArg_W_ID + "' ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Mail_Rate_AIR_Sub(string sArg_Seq, string sArg_Frt_Name, string sArg_MIN, string sArg_N, string sArg_45, string sArg_100, string sArg_300, string sArg_500, 
                                                    string sArg_1000, string sArg_FSC, string sArg_Other, string sArg_Routing, string sArg_Validity)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_RATE_AIR_SUB ( SEQ, FRT_NAME, MIN, N, F_45, F_100, F_300, F_500, F_1000, FSC, OTHER, ROUTING, VALIDITY, W_ID) VALUES ( " +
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
                                "'" + Common.comVarUserID + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Mail_Rate_AIR_Sub_Mail_Seq(string sArg_Seq, string sArg_Frt_Name, string sArg_MIN, string sArg_N, string sArg_45, string sArg_100, string sArg_300, string sArg_500,
                                                    string sArg_1000, string sArg_FSC, string sArg_Other, string sArg_Routing, string sArg_Validity, string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_RATE_AIR_SUB ( SEQ, FRT_NAME, MIN, N, F_45, F_100, F_300, F_500, F_1000, FSC, OTHER, ROUTING, VALIDITY, MAIL_SEQ, W_ID) VALUES ( " +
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
                                "'" + sArg_Mail_Seq + "'" + " ,  " +
                                "'" + Common.comVarUserID + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_PTN_Mail_Mail_Rate_AIR_Sub()
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_RATE_AIR_SUB WHERE W_ID = '" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Mail_Rate_AIR_Sub_Mail_Seq(string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_RATE_AIR_SUB WHERE MAIL_SEQ = '" + sArg_Mail_Seq + "' AND W_ID = '" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
