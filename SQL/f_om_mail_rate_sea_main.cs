using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_mail_rate_sea_main
    {
        public static SqlDataReader get_Mail_Rate_SEA_Main()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_RATE_SEA_MAIN WHERE W_ID = '" + Common.comVarUserID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Rate_SEA_Main_Mail_Seq(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_RATE_SEA_MAIN WHERE MAIL_SEQ = '" + sArg_Mail_Seq + "' AND W_ID = '" + sArg_W_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Mail_Rate_SEA_Main(string sArg_POL, string sArg_POD, string sArg_Item, string sArg_Remark)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_RATE_SEA_MAIN ( POL, POD, ITEM, REMARK, W_ID, W_DT ) VALUES ( " +
                                "'" + sArg_POL + "'" + " , " +
                                "'" + sArg_POD + "'" + " , " +
                                "'" + sArg_Item + "'" + " , " +
                                "'" + sArg_Remark + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Mail_Rate_SEA_Main_Mail_Seq(string sArg_POL, string sArg_POD, string sArg_Item, string sArg_Remark, string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_RATE_SEA_MAIN ( POL, POD, ITEM, REMARK, MAIL_SEQ, W_ID, W_DT ) VALUES ( " +
                                "'" + sArg_POL + "'" + " , " +
                                "'" + sArg_POD + "'" + " , " +
                                "'" + sArg_Item + "'" + " , " +
                                "'" + sArg_Remark + "'" + " , " +
                                "'" + sArg_Mail_Seq + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Mail_Rate_SEA_Main_Mail_Port_Seq(string sArg_POL_Code, string sArg_POD_Code, string sArg_POL, string sArg_POD, string sArg_Item, string sArg_Remark, string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_RATE_SEA_MAIN ( POL_CODE, POD_CODE, POL, POD, ITEM, REMARK, MAIL_SEQ, W_ID, W_DT ) VALUES ( " +
                                "'" + sArg_POL_Code + "'" + " , " +
                                "'" + sArg_POD_Code + "'" + " , " +
                                "'" + sArg_POL + "'" + " , " +
                                "'" + sArg_POD + "'" + " , " +
                                "'" + sArg_Item + "'" + " , " +
                                "'" + sArg_Remark + "'" + " , " +
                                "'" + sArg_Mail_Seq + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_PTN_Mail_Mail_Rate_SEA_Main()
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_RATE_SEA_MAIN WHERE W_ID = '" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Mail_Rate_SEA_Main_Mail_Seq(string sArg_Mail_Seq)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_MAIL_RATE_SEA_MAIN WHERE MAIL_SEQ = '" + sArg_Mail_Seq + "' AND W_ID = '" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
