using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_expense
    {
        public static SqlDataReader get_OM_Expense(string sArg_Expense_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_EXPENSE WHERE EXPENSE_NO = " + "'" + sArg_Expense_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_OM_Expense(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_EXPENSE WHERE ISSUE_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + " ISSUE_DATE <= " + "'" + sArg_Date_2 + "'" +
                                                      " ORDER BY ISSUE_DATE DESC, EXPENSE_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_OM_Expense(string sArg_Date_1, string sArg_Date_2, string sArg_W_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_EXPENSE WHERE (ISSUE_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + " ISSUE_DATE <= " + "'" + sArg_Date_2 + "'" + " ) " + " AND " +
                                                      "  W_ID        = " + "'" + sArg_W_ID + "'" +
                                                      "  ORDER BY ISSUE_DATE DESC, EXPENSE_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_OM_Expense(string sArg_Expense_No, string sArg_Issue_Date, string sArg_Amount, string sArg_Subject, string sArg_Customer, string sArg_Remark, string sArg_DEPT, string sArg_POSI)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_EXPENSE ( EXPENSE_NO, ISSUE_DATE, AMOUNT, SUBJECT, CUSTOMER, REMARK, U_DEPT, U_POSI, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Expense_No + "'" + " , " +
                        "'" + sArg_Issue_Date + "'" + " , " +
                        "'" + sArg_Amount + "'" + " , " +
                        "'" + sArg_Subject + "'" + " , " +
                        "'" + sArg_Customer + "'" + " , " +
                        "'" + sArg_Remark + "'" + " , " +
                        "'" + sArg_DEPT + "'" + " , " +
                        "'" + sArg_POSI + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_OM_Expense(string sArg_Expense_No, string sArg_Issue_Date, string sArg_Amount, string sArg_Subject, string sArg_Customer, string sArg_Remark, string sArg_DEPT, string sArg_POSI)
        {
            //=====
            string sqlText;

            //=====   

            sqlText = "UPDATE F_OM_EXPENSE SET " +
                                " ISSUE_DATE = " + "'" + sArg_Issue_Date + "'" + " , " +
                                " AMOUNT     = " + "'" + sArg_Amount + "'" + " , " +
                                " SUBJECT    = " + "'" + sArg_Subject + "'" + " , " +
                                " CUSTOMER   = " + "'" + sArg_Customer + "'" + " , " +
                                " REMARK     = " + "'" + sArg_Remark + "'" + " , " +
                                " U_DEPT     = " + "'" + sArg_DEPT + "'" + " , " +
                                " U_POSI     = " + "'" + sArg_POSI + "'" + " , " +
                                " W_ID       = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " EXPENSE_NO = " + "'" + sArg_Expense_No + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_OM_Expense(string sArg_Expense_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_EXPENSE WHERE EXPENSE_NO = " + "'" + sArg_Expense_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
