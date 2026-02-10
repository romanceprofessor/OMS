using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_misu_status
    {
        public static SqlDataReader get_MISU_Status(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Tax_Seq)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU_STATUS WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                          " TAX_NO  = " + "'" + sArg_Tax_No + "'" + " AND " +
                                                          " TAX_SEQ = " + "'" + sArg_Tax_Seq + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_MISU_Status(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Tax_Seq, string sArg_Status, string sArg_R_Confirm, string sArg_Deposit_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_MISU_STATUS ( CUST_ID, TAX_NO, TAX_SEQ, STATUS_1, R_CONFIRM_1, DEPOSIT_DATE " +
                                " ) VALUES ( " +
                                "'" + sArg_Cust_ID + "'" + " , " +
                                "'" + sArg_Tax_No + "'" + " , " +
                                "'" + sArg_Tax_Seq + "'" + " , " +
                                "'" + sArg_Status + "'" + " , " +
                                "'" + sArg_R_Confirm + "'" + " ,  " +
                                "'" + sArg_Deposit_Date + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_MISU_Status(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Tax_Seq, string sArg_Status_flag, string sArg_R_Confirm, string sArg_Deposit_Date)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU_STATUS SET STATUS_1    = " + "'" + sArg_Status_flag + "'" + " , " +
                                                 " R_CONFIRM_1 = " + "'" + sArg_R_Confirm + "'" + " ,  " +
                                                 " DEPOSIT_DATE = " + "'" + sArg_Deposit_Date + "'" + "   " +
                                                 " WHERE " +
                                                 " CUST_ID     = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                 " TAX_NO      = " + "'" + sArg_Tax_No + "'" + " AND " +
                                                 " TAX_SEQ     = " + "'" + sArg_Tax_Seq + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_MISU(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Tax_Seq)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_MISU_STATUS WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                 " TAX_NO  = " + "'" + sArg_Tax_No + "'" + " AND " +
                                                 " TAX_SEQ = " + "'" + sArg_Tax_Seq + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
