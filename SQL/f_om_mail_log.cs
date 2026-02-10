using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_mail_log
    {
        public static SqlDataReader get_Mail_Log(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_LOG "
                    + " WHERE SEND_DT >= " + "'" + sArg_Date1 + "'"
                    + " AND SEND_DT <= " + "'" + sArg_Date2 + "'"
                    +"  ORDER BY SEND_DT DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Port_Log(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = " SELECT SEND_NO, SEND_DT, SEND_NAME, RECEIVER_EMAIL, SUBJECT, "
                    + " AIR_POL_CODE, AIR_POD_CODE, SEA_POL_CODE, SEA_POD_CODE, SEND_EMAIL, SEND_ID, RATING "
                    + " FROM F_OM_MAIL_LOG "
                    + " WHERE (SEND_DT >= " + "'" + sArg_Date1 + "'" + " AND SEND_DT <= " + "'" + sArg_Date2 + "') "
                    + " ORDER BY SEND_DT DESC, SEND_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Partner_Select()
        {
            //=====
            string sqlText;

            //=====
            //sqlText = " SELECT B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, ";
            //sqlText = sqlText + " B.FLOGIS_CODE, B.CHECK_WCA, B.CHECK_WPA, B.CHECK_CQR, B.CHECK_PFI, CHECK_AA, CHECK_PPL, CHECK_CLN, CHECK_JCNET, NOT_USED, NOT_SEND ";
            //sqlText = sqlText + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B ";
            //sqlText = sqlText + " WHERE A.RECEIVER_EMAIL = B.EMAIL ";
            //sqlText = sqlText + " AND  ";
            //sqlText = sqlText + " ( ";
            //sqlText = sqlText + " (AIR_POL_CODE <> '' AND NOT AIR_POL_CODE IS NULL) ";
            //sqlText = sqlText + " OR (AIR_POD_CODE <> '' AND NOT AIR_POD_CODE IS NULL) ";
            //sqlText = sqlText + " OR (SEA_POL_CODE <> '' AND NOT SEA_POL_CODE IS NULL) ";
            //sqlText = sqlText + " OR (SEA_POD_CODE <> '' AND NOT SEA_POD_CODE IS NULL) ";
            //sqlText = sqlText + " ) ";
            //sqlText = sqlText + " GROUP BY B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, ";
            //sqlText = sqlText + " B.FLOGIS_CODE, B.CHECK_WCA, B.CHECK_WPA, B.CHECK_CQR, B.CHECK_PFI, CHECK_AA, CHECK_PPL, CHECK_CLN, CHECK_JCNET, NOT_USED, NOT_SEND ";
            //sqlText = sqlText + " ORDER BY B.PTN_NAME ASC ";

            //=====
            sqlText = " SELECT B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, ";
            sqlText = sqlText + " B.FLOGIS_CODE, B.CHECK_WCA, B.CHECK_WPA, B.CHECK_CQR, B.CHECK_PFI, CHECK_AA, CHECK_PPL, CHECK_CLN, CHECK_JCNET, NOT_USED, NOT_SEND ";
            sqlText = sqlText + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B ";
            sqlText = sqlText + " WHERE A.RECEIVER_EMAIL = B.EMAIL ";
            sqlText = sqlText + " AND  ";
            sqlText = sqlText + " A.RATING = 'Y' ";
            sqlText = sqlText + " GROUP BY B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, ";
            sqlText = sqlText + " B.FLOGIS_CODE, B.CHECK_WCA, B.CHECK_WPA, B.CHECK_CQR, B.CHECK_PFI, CHECK_AA, CHECK_PPL, CHECK_CLN, CHECK_JCNET, NOT_USED, NOT_SEND ";
            sqlText = sqlText + " ORDER BY B.PTN_NAME ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Rating(string sArg_Date1, string sArg_Date2, string sArg_Rating)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Rating != "Y") 
            {
                //===== 평가 완료 항목 포함
                sqlText = " SELECT A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE , A.SUBJECT, A.RATING"
                        + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B "
                        + " WHERE (A.SEND_DT >= " + "'" + sArg_Date1 + "'" + " AND A.SEND_DT <= " + "'" + sArg_Date2 + "') "
                        + " AND A.RECEIVER_EMAIL = B.EMAIL "
                        + " GROUP BY A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, A.SUBJECT, A.RATING "
                        + " ORDER BY A.SEND_DT DESC, A.SEND_NO DESC, B.PTN_NAME ASC ";
            }
            else
            {
                //===== 평가 완료 항목 제외
                sqlText = " SELECT A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE , A.SUBJECT, A.RATING"
                        + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B "
                        + " WHERE (A.SEND_DT >= " + "'" + sArg_Date1 + "'" + " AND A.SEND_DT <= " + "'" + sArg_Date2 + "') "
                        + " AND A.RECEIVER_EMAIL = B.EMAIL "
                        + " AND (A.RATING <> 'Y' OR A.RATING IS NULL) "
                        + " GROUP BY A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, A.SUBJECT, A.RATING "
                        + " ORDER BY A.SEND_DT DESC, A.SEND_NO DESC, B.PTN_NAME ASC ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Rating(string sArg_Send_No, string sArg_Rating)
        {
            //=====
            string sqlText;

            //=====
             //=====
            if (sArg_Rating != "Y")
            {
                //===== 평가 완료 항목 포함
                sqlText = " SELECT A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE , A.SUBJECT, A.RATING"
                        + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B "
                        + " WHERE A.SEND_NO = " + "'" + sArg_Send_No + "' "
                        + " AND A.RECEIVER_EMAIL = B.EMAIL "
                        + " GROUP BY A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, A.SUBJECT, A.RATING "
                        + " ORDER BY A.SEND_DT DESC, A.SEND_NO DESC, B.PTN_NAME ASC ";
            }
            else
            {
                //===== 평가 완료 항목 제외
                sqlText = " SELECT A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE , A.SUBJECT, A.RATING"
                        + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B "
                        + " WHERE A.SEND_NO = " + "'" + sArg_Send_No + "' "
                        + " AND A.RECEIVER_EMAIL = B.EMAIL "
                        + " AND (A.RATING <> 'Y' OR A.RATING IS NULL) "
                        + " GROUP BY A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE, A.SUBJECT, A.RATING "
                        + " ORDER BY A.SEND_DT DESC, A.SEND_NO DESC, B.PTN_NAME ASC ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Log_SN(string sArg_Send_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MAIL_LOG WHERE SEND_NO LIKE '%" + sArg_Send_No + "%' ORDER BY SEND_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Mail_Log_Rating(string sArg_Send_No, string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            //=====
            
            sqlText = " SELECT A.RECEIVER_EMAIL, A.SEND_NO, A.SEND_DT, A.SEND_NAME, A.SEND_ID, B.PTN_NAME, B.DEST_CODE, A.AIR_POL_CODE, A.AIR_POD_CODE, A.SEA_POL_CODE, A.SEA_POD_CODE , A.SUBJECT"
                    + " FROM F_OM_MAIL_LOG A, F_OM_PTN_MAIL_BODY B "
                    + " WHERE A.RECEIVER_EMAIL = B.EMAIL "
                    + " AND B.PTN_NAME = " + "'" + sArg_PTN_Name + "'" 
                    + " AND SEND_NO = " + "'" + sArg_Send_No + "' "                     
                    + " ORDER BY A.SEND_DT DESC, A.SEND_NO DESC, B.PTN_NAME ASC ";
            
         
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
     
        public static string save_Mail_Log(string sArg_Subject, string sArg_Air_POL, string sArg_Air_POD, string sArg_Sea_POL, string sArg_Sea_POD, 
                                           string sArg_Receiver_Email, string sArg_Send_Email, string sArg_Send_Name)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_LOG ( SUBJECT, AIR_POL, AIR_POD, SEA_POL, SEA_POD, RECEIVER_EMAIL, SEND_EMAIL, SEND_NAME, SEND_ID, SEND_DT) VALUES ( " +
                                "'" + sArg_Subject + "'" + " , " +
                                "'" + sArg_Air_POL + "'" + " , " +
                                "'" + sArg_Air_POD + "'" + " , " +
                                "'" + sArg_Sea_POL + "'" + " , " +
                                "'" + sArg_Sea_POD + "'" + " , " +
                                "'" + sArg_Receiver_Email + "'" + " , " +
                                "'" + sArg_Send_Email + "'" + " , " +
                                "'" + sArg_Send_Name + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Mail_Port_Log(string sArg_Send_No, string sArg_Subject, string sArg_Air_POL_Code, string sArg_Air_POL, string sArg_Air_POD_Code, string sArg_Air_POD, string sArg_Sea_POL_Code, 
                                           string sArg_Sea_POL, string sArg_Sea_POD_Code, string sArg_Sea_POD, string sArg_Receiver_Email, string sArg_Send_Email, string sArg_Send_Name)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_MAIL_LOG ( SEND_NO, SUBJECT, AIR_POL_CODE, AIR_POL, AIR_POD_CODE, AIR_POD, SEA_POL_CODE, SEA_POL, SEA_POD_CODE, SEA_POD, RECEIVER_EMAIL, SEND_EMAIL, SEND_NAME, SEND_ID, SEND_DT) VALUES ( " +
                                "'" + sArg_Send_No + "'" + " , " +
                                "'" + sArg_Subject + "'" + " , " +
                                "'" + sArg_Air_POL_Code + "'" + " , " +
                                "'" + sArg_Air_POL + "'" + " , " +
                                "'" + sArg_Air_POD_Code + "'" + " , " +
                                "'" + sArg_Air_POD + "'" + " , " +
                                "'" + sArg_Sea_POL_Code + "'" + " , " +
                                "'" + sArg_Sea_POL + "'" + " , " +
                                "'" + sArg_Sea_POD_Code + "'" + " , " +
                                "'" + sArg_Sea_POD + "'" + " , " +
                                "'" + sArg_Receiver_Email + "'" + " , " +
                                "'" + sArg_Send_Email + "'" + " , " +
                                "'" + sArg_Send_Name + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Mail_Port_Log(string sArg_Send_No, string sArg_Receiver_Email)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "UPDATE F_OM_MAIL_LOG SET " +
                                             " RATING = 'Y' " +
                                             " WHERE SEND_NO = " + "'" + sArg_Send_No + "'" +
                                             " AND RECEIVER_EMAIL = " + "'" + sArg_Receiver_Email + "'";                                            

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

      
    }
}
