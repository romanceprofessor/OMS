using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_job_work
    {
        public static SqlDataReader get_Job_Work(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_JOB_WORK WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Job_Work_Pickup(string sArg_Booking_No, string sArg_C_Pickup)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_JOB_WORK ( B_REF_NO, P_CONFIRM, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_C_Pickup + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Job_Work_Document(string sArg_Booking_No, string sArg_C_DOC, string sArg_C_SR, string sArg_C_EDI)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_JOB_WORK ( B_REF_NO, D_DOC, D_SR, D_EDI, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_C_DOC + "'" + " , " +
                        "'" + sArg_C_SR + "'" + " , " +
                        "'" + sArg_C_EDI + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Job_Work_ETD(string sArg_Booking_No, string sArg_C_ETD, string sArg_C_REQ, string sArg_C_ISS, string sArg_C_TRANS, string sArg_C_PREALERT)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_JOB_WORK ( B_REF_NO, E_ETD, E_REQ, E_ISS, E_TRAN, E_PREALERT, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_C_ETD + "'" + " , " +
                        "'" + sArg_C_REQ + "'" + " , " +
                        "'" + sArg_C_ISS + "'" + " , " +
                        "'" + sArg_C_TRANS + "'" + " , " +
                        "'" + sArg_C_PREALERT + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Job_Work_Pickup(string sArg_Booking_No, string sArg_C_Pickup)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_JOB_WORK SET " +
                            " P_CONFIRM = " + "'" + sArg_C_Pickup + "'" + " , " +
                            " W_ID      = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT      = " + "'" + Common.comVarUserDate + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO  = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Job_Work_Document(string sArg_Booking_No, string sArg_C_DOC, string sArg_C_SR, string sArg_C_EDI)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_JOB_WORK SET " +
                            " D_DOC    = " + "'" + sArg_C_DOC + "'" + " , " +
                            " D_SR     = " + "'" + sArg_C_SR + "'" + " , " +
                            " D_EDI    = " + "'" + sArg_C_EDI + "'" + " , " +
                            " W_ID     = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT     = " + "'" + Common.comVarUserDate + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Job_Work_ETD(string sArg_Booking_No, string sArg_C_ETD, string sArg_C_REQ, string sArg_C_ISS, string sArg_C_TRANS, string sArg_C_PREALERT)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_JOB_WORK SET " +
                            " E_ETD      = " + "'" + sArg_C_ETD + "'" + " , " +
                            " E_REQ      = " + "'" + sArg_C_REQ + "'" + " , " +
                            " E_ISS      = " + "'" + sArg_C_ISS + "'" + " , " +
                            " E_TRAN     = " + "'" + sArg_C_TRANS + "'" + " , " +
                            " E_PREALERT = " + "'" + sArg_C_PREALERT + "'" + " , " +
                            " W_ID       = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO   = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }
    }
}
