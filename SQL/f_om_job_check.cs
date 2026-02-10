
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_job_check
    {
        public static SqlDataReader get_Job_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_JOB_CHECK WHERE B_REF_NO = " + "'" + sArg_B_REF_No + "'" +" AND " + "CUST_ID = " + "'" + sArg_CUST_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string insert_Job_Check(string sArg_B_REF_No,   string sArg_CUST_ID,        string sArg_Customs_CHK, string sArg_Customs_COMP, string sArg_Customs_ACT,
                                              string sArg_Truck_CHK,  string sArg_Truck_COMP,     string sArg_Truck_ACT,   string sArg_Insu_CHK,     string sArg_Insu_COMP,   string sArg_Insu_ACT,
                                              string sArg_Doc_CHK,    string sArg_Doc_ACT,        string sArg_Packing_CHK, string sArg_Packing_COMP, string sArg_Packing_ACT,
                                              string sArg_CFS_CHK,    string sArg_CFS_COMP,       string sArg_CFS_ACT, 
                                              string sArg_Mail_0_CHK, string sArg_Mail_0_Send_DT, string sArg_Mail_0_ACT,
                                              string sArg_Mail_1_CHK, string sArg_Mail_1_Send_DT, string sArg_Mail_1_ACT,
                                              string sArg_Mail_2_CHK, string sArg_Mail_2_Send_DT, string sArg_Mail_2_ACT,  
                                              string sArg_Mail_3_CHK, string sArg_Mail_3_Send_DT, string sArg_Mail_3_ACT,
                                              string sArg_Mail_4_CHK, string sArg_Mail_4_Send_DT, string sArg_Mail_4_ACT)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_JOB_CHECK ( B_REF_NO,    CUST_ID, " +
                                                  " CUSTOMS_CHK, CUSTOMS_COMP,   CUSTOMS_ACT, " +
                                                  " TRUCK_CHK,   TRUCK_COMP,     TRUCK_ACT, " +
                                                  " INSU_CHK,    INSU_COMP,      INSU_ACT, " +
                                                  " DOC_CHK,     DOC_ACT, " +
                                                  " PACKING_CHK, PACKING_COMP,   PACKING_ACT, " +
                                                  " CFS_CHK,     CFS_COMP,       CFS_ACT, " +
                                                  " MAIL_0_CHK,  MAIL_0_SEND_DT, MAIL_0_ACT, " +
                                                  " MAIL_1_CHK,  MAIL_1_SEND_DT, MAIL_1_ACT, " +
                                                  " MAIL_2_CHK,  MAIL_2_SEND_DT, MAIL_2_ACT, " +
                                                  " MAIL_3_CHK,  MAIL_3_SEND_DT, MAIL_3_ACT, " +
                                                  " MAIL_4_CHK,  MAIL_4_SEND_DT, MAIL_4_ACT,  W_ID, W_DT  " +
                        " ) VALUES ( " +
                        "'" + sArg_B_REF_No + "'" + " , " +
                        "'" + sArg_CUST_ID + "'" + " , " +

                        "'" + sArg_Customs_CHK + "'" + " , " +
                        "'" + sArg_Customs_COMP + "'" + " , " +
                        "'" + sArg_Customs_ACT + "'" + " , " +

                        "'" + sArg_Truck_CHK + "'" + " , " +
                        "'" + sArg_Truck_COMP + "'" + " , " +
                        "'" + sArg_Truck_ACT + "'" + " , " +

                        "'" + sArg_Insu_CHK + "'" + " , " +
                        "'" + sArg_Insu_COMP + "'" + " , " +
                        "'" + sArg_Insu_ACT + "'" + " , " +

                        "'" + sArg_Doc_CHK + "'" + " , " +
                        "'" + sArg_Doc_ACT + "'" + " , " +

                        "'" + sArg_Packing_CHK + "'" + " , " +
                        "'" + sArg_Packing_COMP + "'" + " , " +
                        "'" + sArg_Packing_ACT + "'" + " , " +

                        "'" + sArg_CFS_CHK + "'" + " , " +
                        "'" + sArg_CFS_COMP + "'" + " , " +
                        "'" + sArg_CFS_ACT + "'" + " , " +

                        "'" + sArg_Mail_0_CHK + "'" + " , " +
                        "'" + sArg_Mail_0_Send_DT + "'" + " , " +
                        "'" + sArg_Mail_0_ACT + "'" + " , " +

                        "'" + sArg_Mail_1_CHK + "'" + " , " +
                        "'" + sArg_Mail_1_Send_DT + "'" + " , " +
                        "'" + sArg_Mail_1_ACT + "'" + " , " +

                        "'" + sArg_Mail_2_CHK + "'" + " , " +
                        "'" + sArg_Mail_2_Send_DT + "'" + " , " +
                        "'" + sArg_Mail_2_ACT + "'" + " , " +

                        "'" + sArg_Mail_3_CHK + "'" + " , " +
                        "'" + sArg_Mail_3_Send_DT + "'" + " , " +
                        "'" + sArg_Mail_3_ACT + "'" + " , " +

                        "'" + sArg_Mail_4_CHK + "'" + " , " +
                        "'" + sArg_Mail_4_Send_DT + "'" + " , " +
                        "'" + sArg_Mail_4_ACT + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "INSERT";

        }

        public static string update_Job_Check(string sArg_B_REF_No,   string sArg_CUST_ID,        string sArg_Customs_CHK, string sArg_Customs_COMP, string sArg_Customs_ACT,
                                              string sArg_Truck_CHK,  string sArg_Truck_COMP,     string sArg_Truck_ACT,   string sArg_Insu_CHK,     string sArg_Insu_COMP,   string sArg_Insu_ACT,
                                              string sArg_Doc_CHK,    string sArg_Doc_ACT,        string sArg_Packing_CHK, string sArg_Packing_COMP, string sArg_Packing_ACT,
                                              string sArg_CFS_CHK,    string sArg_CFS_COMP,       string sArg_CFS_ACT, 
                                              string sArg_Mail_0_CHK, string sArg_Mail_0_Send_DT, string sArg_Mail_0_ACT,
                                              string sArg_Mail_1_CHK, string sArg_Mail_1_Send_DT, string sArg_Mail_1_ACT,
                                              string sArg_Mail_2_CHK, string sArg_Mail_2_Send_DT, string sArg_Mail_2_ACT,  
                                              string sArg_Mail_3_CHK, string sArg_Mail_3_Send_DT, string sArg_Mail_3_ACT,
                                              string sArg_Mail_4_CHK, string sArg_Mail_4_Send_DT, string sArg_Mail_4_ACT)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                             "CUSTOMS_CHK    = " + "'" + sArg_Customs_CHK + "'" + " , " +
                             "CUSTOMS_COMP   = " + "'" + sArg_Customs_COMP + "'" + " , " +
                             "CUSTOMS_ACT    = " + "'" + sArg_Customs_ACT + "'" + " , " +
                             "TRUCK_CHK      = " + "'" + sArg_Truck_CHK + "'" + " , " +
                             "TRUCK_COMP     = " + "'" + sArg_Truck_COMP + "'" + " , " +
                             "TRUCK_ACT      = " + "'" + sArg_Truck_ACT + "'" + " , " +
                             "INSU_CHK       = " + "'" + sArg_Insu_CHK + "'" + " , " +
                             "INSU_COMP      = " + "'" + sArg_Insu_COMP + "'" + " , " +
                             "INSU_ACT       = " + "'" + sArg_Insu_ACT + "'" + " , " +
                             "DOC_CHK        = " + "'" + sArg_Doc_CHK + "'" + " , " +
                             "DOC_ACT        = " + "'" + sArg_Doc_ACT + "'" + " , " +
                             "PACKING_CHK    = " + "'" + sArg_Packing_CHK + "'" + " , " +
                             "PACKING_COMP   = " + "'" + sArg_Packing_COMP + "'" + " , " +
                             "PACKING_ACT    = " + "'" + sArg_Packing_ACT + "'" + " , " +
                             "CFS_CHK        = " + "'" + sArg_CFS_CHK + "'" + " , " +
                             "CFS_COMP       = " + "'" + sArg_CFS_COMP + "'" + " , " +
                             "CFS_ACT        = " + "'" + sArg_CFS_ACT + "'" + " , " +
                             "MAIL_0_CHK     = " + "'" + sArg_Mail_0_CHK + "'" + " , " +
                             //"MAIL_0_SEND_DT = " + "'" + sArg_Mail_0_Send_DT + "'" + " , " +
                             //"MAIL_0_ACT     = " + "'" + sArg_Mail_0_ACT + "'" + " , " +
                             "MAIL_1_CHK     = " + "'" + sArg_Mail_1_CHK + "'" + " , " +
                             //"MAIL_1_SEND_DT = " + "'" + sArg_Mail_1_Send_DT + "'" + " , " +
                             //"MAIL_1_ACT     = " + "'" + sArg_Mail_1_ACT + "'" + " , " +
                             "MAIL_2_CHK     = " + "'" + sArg_Mail_2_CHK + "'" + " , " +
                             //"MAIL_2_SEND_DT = " + "'" + sArg_Mail_2_Send_DT + "'" + " , " +
                             //"MAIL_2_ACT     = " + "'" + sArg_Mail_2_ACT + "'" + " , " +
                             "MAIL_3_CHK     = " + "'" + sArg_Mail_3_CHK + "'" + " , " +
                             //"MAIL_3_SEND_DT = " + "'" + sArg_Mail_3_Send_DT + "'" + " , " +
                             //"MAIL_3_ACT     = " + "'" + sArg_Mail_3_ACT + "'" + " , " +
                             "MAIL_4_CHK     = " + "'" + sArg_Mail_4_CHK + "'" + " , " +
                             //"MAIL_4_SEND_DT = " + "'" + sArg_Mail_4_Send_DT + "'" + " , " +
                             //"MAIL_4_ACT     = " + "'" + sArg_Mail_4_ACT + "'" + " , " +
                             "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                             "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                             "WHERE " +
                             "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                             "CUST_ID  = " + "'" + sArg_CUST_ID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string update_Job_Check(string sArg_B_REF_No, string sArg_CUST_ID, string sArg_Mail_Type)
        {
            //=====
            string sqlText = "";
            string sSysDate;

            //=====
            sSysDate = Common.GetSystemDate_1();

            //=====
            if (sArg_Mail_Type == "Mail_0")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                               "MAIL_0_CHK     = " + "'" + "Y" + "'" + " , " +
                               "MAIL_0_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                               "MAIL_0_ACT     = " + "'" + "Y" + "'" + " , " +
                               "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                               "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                               "WHERE " +
                               "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                               "CUST_ID  = " + "'" + sArg_CUST_ID + "'";
            }

            if (sArg_Mail_Type == "Mail_1")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                 "MAIL_1_CHK     = " + "'" + "Y" + "'" + " , " +
                                 "MAIL_1_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                                 "MAIL_1_ACT     = " + "'" + "Y" + "'" + " , " +
                                 "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                 "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                 "WHERE " +
                                 "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'";
            }

            if (sArg_Mail_Type == "Mail_2")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                 "MAIL_2_CHK     = " + "'" + "Y" + "'" + " , " +
                                 "MAIL_2_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                                 "MAIL_2_ACT     = " + "'" + "Y" + "'" + " , " +
                                 "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                 "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                 "WHERE " +
                                 "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'";
            }

            if (sArg_Mail_Type == "Mail_3")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                 "MAIL_3_CHK     = " + "'" + "Y" + "'" + " , " +
                                 "MAIL_3_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                                 "MAIL_3_ACT     = " + "'" + "Y" + "'" + " , " +
                                 "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                 "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                 "WHERE " +
                                 "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'";
            }

            if (sArg_Mail_Type == "Mail_4")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                 "MAIL_4_CHK     = " + "'" + "Y" + "'" + " , " +
                                 "MAIL_4_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                                 "MAIL_4_ACT     = " + "'" + "Y" + "'" + " , " +
                                 "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                 "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                 "WHERE " +
                                 "B_REF_NO = " + "'" + sArg_B_REF_No + "'" + " AND " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'";
            }

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Job_Check_Truck_ACT(string sArg_B_REF_No, string sArg_Truck_Name, string sArg_Action_Check)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_B_REF_No != "" && sArg_Truck_Name != "" && sArg_Action_Check != "")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                    "TRUCK_CHK  = " + "'" + "Y" + "'" + " , " +
                                    "TRUCK_COMP = " + "'" + sArg_Truck_Name + "'" + " , " +
                                    "TRUCK_ACT  = " + "'" + sArg_Action_Check + "'" + " , " +
                                    "W_ID       = " + "'" + "SYS" + "'" + " , " +
                                    "W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                                    "WHERE " +
                                    "B_REF_NO   = " + "'" + sArg_B_REF_No + "'";

                Common.DataReaderExcInsertUpdate(sqlText);
            }

            return "UPDATE";
        }

        public static string update_Job_Check_Mail_1_ACT(string sArg_B_REF_No, string sArg_Action_Check)
        {
            //=====
            string sqlText, sSysDate;

            //=====
            sSysDate = Common.GetSystemDate_1();

            //=====
            if (sArg_B_REF_No != "")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                    "MAIL_1_CHK     = " + "'" + "Y" + "'" + " , " +
                                    "MAIL_1_SEND_DT = " + "'" + sSysDate + "'" + " , " +
                                    "MAIL_1_ACT     = " + "'" + sArg_Action_Check + "'" + " , " +
                                    "W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                    "W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                    "WHERE " +
                                    "B_REF_NO       = " + "'" + sArg_B_REF_No + "'";

                Common.DataReaderExcInsertUpdate(sqlText);
            }

            return "UPDATE";
        }

        public static string update_Job_Check_Customs_ACT(string sArg_B_REF_No, string sArg_Customs_Name, string sArg_Action_Check)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_B_REF_No != "" && sArg_Customs_Name != "" && sArg_Action_Check != "")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                    "CUSTOMS_CHK  = " + "'" + "Y" + "'" + " , " +
                                    "CUSTOMS_COMP = " + "'" + sArg_Customs_Name + "'" + " , " +
                                    "CUSTOMS_ACT  = " + "'" + sArg_Action_Check + "'" + " , " +
                                    "W_ID       = " + "'" + "SYS" + "'" + " , " +
                                    "W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                                    "WHERE " +
                                    "B_REF_NO   = " + "'" + sArg_B_REF_No + "'";

                Common.DataReaderExcInsertUpdate(sqlText);
            }

            return "UPDATE";
        }

        public static string update_Job_Check_Insurance_ACT(string sArg_B_REF_No, string sArg_Insurance_Name, string sArg_Action_Check)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_B_REF_No != "" && sArg_Insurance_Name != "" && sArg_Action_Check != "")
            {
                sqlText = "UPDATE F_OM_JOB_CHECK SET " +
                                    "INSU_CHK  = " + "'" + "Y" + "'" + " , " +
                                    "INSU_COMP = " + "'" + sArg_Insurance_Name + "'" + " , " +
                                    "INSU_ACT  = " + "'" + sArg_Action_Check + "'" + " , " +
                                    "W_ID       = " + "'" + "SYS" + "'" + " , " +
                                    "W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                                    "WHERE " +
                                    "B_REF_NO   = " + "'" + sArg_B_REF_No + "'";

                Common.DataReaderExcInsertUpdate(sqlText);
            }

            return "UPDATE";
        }


        public static string delete_Job_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_JOB_CHECK WHERE B_REF_NO = " + "'" + sArg_B_REF_No + "'" +" AND "+"CUST_ID = " + "'" + sArg_CUST_ID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
