using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_misu
    {
        public static SqlDataReader get_MISU()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU ORDER BY CUST_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU(string sArg_Sales_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU WHERE SALES_ID = " + "'" + sArg_Sales_ID + "'" + " ORDER BY CUST_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU(string sArg_Cust_ID, string sArg_Tax_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                   " TAX_NO  = " + "'" + sArg_Tax_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Tax_Seq)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                   " TAX_NO  = " + "'" + sArg_Tax_No + "'" + " AND " +
                                                   " TAX_SEQ = " + "'" + sArg_Tax_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_1(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT SUM(CONVERT(FLOAT, MISU_AMOUNT)) AS MISU_AMOUNT FROM F_OM_MISU WHERE " +
                                            "(TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + ") ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_2(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT SUBSTRING(TAX_DATE, 1, 6) AS TAX_DATE, SUM(CONVERT(FLOAT, MISU_AMOUNT)) AS MISU_AMOUNT FROM F_OM_MISU WHERE " +
                                            "(TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + ") " +
                                            " GROUP BY SUBSTRING(TAX_DATE, 1, 6) ORDER BY SUBSTRING(TAX_DATE, 1, 6) ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_3(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT CUST_NAME, SALES_NAME, MISU_AMOUNT FROM F_OM_MISU WHERE " +
                                            "(TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + ") " +
                                            " ORDER BY 3 DESC ";

            //sqlText = "SELECT CUST_NAME, SALES_NAME, SUM(CONVERT(FLOAT, MISU_AMOUNT)) AS MISU_AMOUNT FROM F_OM_MISU WHERE " +
            //                                "(TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + ") " +
            //                                " GROUP BY CUST_NAME, SALES_NAME ORDER BY 3 DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status_Display()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ WHERE A.DISPLAY = 'Y' ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status(string sArg_Sales_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ " + 
                                             " WHERE SALES_ID IN " + "(" + sArg_Sales_ID + ")" + " ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }       

        public static SqlDataReader get_MISU_Join_MISU_Status_Display(string sArg_Sales_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ " +
                                             " WHERE SALES_ID IN " + "(" + sArg_Sales_ID + ")" + " AND A.DISPLAY = 'Y' ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }       

        public static SqlDataReader get_MISU_Join_MISU_Status(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ " +
                                             " WHERE (A.TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "A.TAX_DATE <= " + "'" + sArg_Date_2 + "'" + ") ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status_1(string sArg_Sales_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ " +
                                             " WHERE SALES_Name IN " + "(" + sArg_Sales_Name + ")" + " ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status_1_Display(string sArg_Sales_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU A LEFT OUTER JOIN F_OM_MISU_STATUS B ON A.CUST_ID = B.CUST_ID AND A.TAX_NO = B.TAX_NO AND A.TAX_SEQ = B.TAX_SEQ " +
                                             " WHERE SALES_Name IN " + "(" + sArg_Sales_Name + ")" + " AND A.DISPLAY = 'Y' ORDER BY TAX_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_GroupBy_Status(string sArg_Status)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT CUST_ID, CUST_NAME, SUM(CONVERT(FLOAT, MISU_AMOUNT)) AS MISU_AMOUNT FROM F_OM_MISU WHERE STATUS = " + "'" + sArg_Status + "'" + " GROUP BY CUST_ID, CUST_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_VN(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT SUM(CONVERT(FLOAT, A.MISU_AMOUNT)) AS MISU_AMOUNT, SUM(CONVERT(FLOAT, B.AMOUNT)) AS AMOUNT, SUM(CONVERT(FLOAT, A.MISU_AMOUNT)) - SUM(CONVERT(FLOAT, B.AMOUNT)) AS BAL_AMOUNT " +
                      "FROM FLOGIS_VNM.FLOGIS.DBO.F_OM_MISU A LEFT OUTER JOIN FLOGIS_VNM.FLOGIS.DBO.V_DEPO_WITH B ON A.REF_NO = B.REF_NO AND A.REF_SEQ = B.REF_SEQ " +
                                     " WHERE (TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + " ) ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_VN_Month(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT SUBSTRING(A.TAX_DATE, 1, 6) AS TAX_DATE, SUM(CONVERT(FLOAT, A.MISU_AMOUNT)) AS MISU_AMOUNT, SUM(CONVERT(FLOAT, B.AMOUNT)) AS AMOUNT, SUM(CONVERT(FLOAT, A.MISU_AMOUNT)) - SUM(CONVERT(FLOAT, B.AMOUNT)) AS BAL_AMOUNT " +
                      "FROM FLOGIS_VNM.FLOGIS.DBO.F_OM_MISU A LEFT OUTER JOIN FLOGIS_VNM.FLOGIS.DBO.V_DEPO_WITH B ON A.REF_NO = B.REF_NO AND A.REF_SEQ = B.REF_SEQ " +
                                     " WHERE (TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "TAX_DATE <= " + "'" + sArg_Date_2 + "'" + " ) " +
                                     "        GROUP BY SUBSTRING(TAX_DATE, 1, 6) ORDER BY SUBSTRING(TAX_DATE, 1, 6) ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_MISU_Join_MISU_Status_VN(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * " +
                      "FROM FLOGIS_VNM.FLOGIS.DBO.F_OM_MISU A LEFT OUTER JOIN FLOGIS_VNM.FLOGIS.DBO.V_DEPO_WITH B ON A.REF_NO = B.REF_NO AND A.REF_SEQ = B.REF_SEQ " +
                                     " WHERE (A.TAX_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "A.TAX_DATE <= " + "'" + sArg_Date_2 + "'" + " ) " +
                                     "        AND (B.AMOUNT IS NULL OR B.AMOUNT = '' OR B.AMOUNT = '0') ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_MISU(string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Tax_No, string sArg_Tax_Seq, string sArg_Tax_Date, string sArg_Misu_Amount, string sArg_Misu_Contents, 
                                       string sArg_Status, string sArg_Sales_ID, string sArg_Sales_Name, string sArg_R_Confirm)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_MISU ( CUST_ID, CUST_NAME, TAX_NO, TAX_SEQ, TAX_DATE, MISU_AMOUNT, MISU_CONTENTS, STATUS, SALES_ID, SALES_NAME, R_CONFIRM " +
                                " ) VALUES ( " +
                                "'" + sArg_Cust_ID + "'" + " , " +
                                "'" + sArg_Cust_Name + "'" + " , " +
                                "'" + sArg_Tax_No + "'" + " , " +
                                "'" + sArg_Tax_Seq + "'" + " , " +
                                "'" + sArg_Tax_Date + "'" + " , " +
                                "'" + sArg_Misu_Amount + "'" + " , " +
                                "'" + sArg_Misu_Contents + "'" + " , " +
                                "'" + sArg_Status + "'" + " , " +
                                "'" + sArg_Sales_ID + "'" + " , " +
                                "'" + sArg_Sales_Name + "'" + " , " +
                                "'" + sArg_R_Confirm + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_MISU_Display(string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Tax_No, string sArg_Tax_Seq, string sArg_Tax_Date, string sArg_Misu_Amount, string sArg_Misu_Contents,
                                       string sArg_Status, string sArg_Sales_ID, string sArg_Sales_Name, string sArg_R_Confirm, string sArg_Display)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_MISU ( CUST_ID, CUST_NAME, TAX_NO, TAX_SEQ, TAX_DATE, MISU_AMOUNT, MISU_CONTENTS, STATUS, SALES_ID, SALES_NAME, R_CONFIRM, DISPLAY " +
                                " ) VALUES ( " +
                                "'" + sArg_Cust_ID + "'" + " , " +
                                "'" + sArg_Cust_Name + "'" + " , " +
                                "'" + sArg_Tax_No + "'" + " , " +
                                "'" + sArg_Tax_Seq + "'" + " , " +
                                "'" + sArg_Tax_Date + "'" + " , " +
                                "'" + sArg_Misu_Amount + "'" + " , " +
                                "'" + sArg_Misu_Contents + "'" + " , " +
                                "'" + sArg_Status + "'" + " , " +
                                "'" + sArg_Sales_ID + "'" + " , " +
                                "'" + sArg_Sales_Name + "'" + " , " +
                                "'" + sArg_R_Confirm + "'" + " ,  " +
                                "'" + sArg_Display + "'" + "   " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_MISU(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Status_flag)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU SET STATUS    = " + "'" + sArg_Status_flag + "'" + "   " +
                                          " WHERE " +
                                          " CUST_ID   = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                          " TAX_NO    = " + "'" + sArg_Tax_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_MISU(string sArg_Cust_ID, string sArg_Tax_No, string sArg_Status_flag, string sArg_R_Confirm)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU SET STATUS    = " + "'" + sArg_Status_flag + "'" + " , " +
                                          " R_CONFIRM = " + "'" + sArg_R_Confirm + "'" + "   " +
                                          " WHERE " +
                                          " CUST_ID   = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                          " TAX_NO    = " + "'" + sArg_Tax_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_MISU_Display(string sArg_Display, string sArg_Tax_No, string sArg_Tax_Seq)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_MISU SET DISPLAY    = " + "'" + sArg_Display + "'" + "  " +                                         
                                          " WHERE " +
                                          " TAX_SEQ   = " + "'" + sArg_Tax_Seq + "'" + " AND " +
                                          " TAX_NO    = " + "'" + sArg_Tax_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_MISU()
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_MISU ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_MISU(string sArg_Tax_No)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_MISU WHERE TAX_NO = " + "'" + sArg_Tax_No + "'";
                        
            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }



    }
}
