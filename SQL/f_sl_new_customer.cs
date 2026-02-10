using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_sl_new_customer
    {
        public static SqlDataReader get_New_Customer(string sArg_Year)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_SL_NEW_CUSTOMER WHERE SUBSTRING(S_DATE, 1, 4) = " + "'" + sArg_Year + "'" + " ORDER BY S_DATE DESC, CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_New_Customer(string sArg_YYYYMM_1, string sArg_YYYYMM_2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_SL_NEW_CUSTOMER WHERE (S_DATE >= " + "'" + sArg_YYYYMM_1 + "'" + " AND " + "S_DATE <= " + "'" + sArg_YYYYMM_2 + "'" + ") " + " ORDER BY S_DATE DESC, CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_New_Customer_GroupBy_SalesMan(string sArg_YYYYMM_1, string sArg_YYYYMM_2, string sArg_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Flag == "대리점포함")
            {
                sqlText = "SELECT SALES_MAN FROM F_SL_NEW_CUSTOMER WHERE (S_DATE >= " + "'" + sArg_YYYYMM_1 + "'" + " AND " + "S_DATE <= " + "'" + sArg_YYYYMM_2 + "'" + ") " +
                                                                        " GROUP BY SALES_MAN ORDER BY SALES_MAN ";
            }
            else
            {
                sqlText = "SELECT SALES_MAN FROM F_SL_NEW_CUSTOMER WHERE (S_DATE >= " + "'" + sArg_YYYYMM_1 + "'" + " AND " + "S_DATE <= " + "'" + sArg_YYYYMM_2 + "'" + ") AND CHECK_1 <> '대리점' " +
                                                                        " GROUP BY SALES_MAN ORDER BY SALES_MAN ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_New_Customer_Duple_Customer(string sArg_YYYYMM_1, string sArg_YYYYMM_2, string sArg_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Flag == "대리점포함")
            {
                sqlText = "SELECT CUST_ID, CUST_NAME, COUNT(*) AS CNT FROM F_SL_NEW_CUSTOMER WHERE (S_DATE >= " + "'" + sArg_YYYYMM_1 + "'" + " AND " + "S_DATE <= " + "'" + sArg_YYYYMM_2 + "'" + ") " +
                                                                                                  " GROUP BY CUST_ID, CUST_NAME HAVING COUNT(*) > 1 ORDER BY CUST_ID ";
            }
            else
            {
                sqlText = "SELECT CUST_ID, CUST_NAME, COUNT(*) AS CNT FROM F_SL_NEW_CUSTOMER WHERE (S_DATE >= " + "'" + sArg_YYYYMM_1 + "'" + " AND " + "S_DATE <= " + "'" + sArg_YYYYMM_2 + "'" + ") AND " +
                                                                                                  " CHECK_1 <> '대리점' " +
                                                                                                  " GROUP BY CUST_ID, CUST_NAME HAVING COUNT(*) > 1 ORDER BY CUST_ID ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_New_Customer(string sAgr_Month, string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Cust_Flag, string sArg_Sales_Man, string sArg_Dept_Name, string sArg_Profit)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_NEW_CUSTOMER (S_DATE, CUST_ID, CUST_NAME, CUST_FLAG, SALES_MAN, CHECK_1, PROFIT " +
                            " ) VALUES ( " +
                            "'" + sAgr_Month + "'" + " , " +
                            "'" + sArg_Cust_ID + "'" + " , " +
                            "'" + sArg_Cust_Name + "'" + " , " +
                            "'" + sArg_Cust_Flag + "'" + " , " +
                            "'" + sArg_Sales_Man + "'" + " , " +
                            "'" + sArg_Dept_Name + "'" + " , " +
                            "'" + sArg_Profit + "'" +
                            " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "Save";
        }

        public static string delete_New_Customer(string sAgr_Month)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "DELETE FROM F_SL_NEW_CUSTOMER WHERE S_DATE = " + "'" + sAgr_Month + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "Delete";
        }
    }
}
