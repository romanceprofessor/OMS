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
    class f_om_sales_ptn_detail
    {
        public static SqlDataReader get_Sales_PTN_Detail(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_PTN_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_PTN_Detail_VNM(string sArg_Cust_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_PTN_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Sales_PTN_Detail(string sArg_Cust_id, string sArg_PTN_Detail)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_SALES_PTN_DETAIL ( CUST_ID, PTN_DETAIL " +
                            ") VALUES ( " +
                            "'" + sArg_Cust_id + "'" + " , " +
                            "'" + sArg_PTN_Detail + "'" + " ) ";
                            
            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Detail(string sArg_Cust_id, string sArg_PTN_Detail)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_PTN_DETAIL SET PTN_DETAIL = " + "'" + sArg_PTN_Detail + "'" + "   " +
                                                      " WHERE " +
                                                      " CUST_ID    = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_PTN_Detail_Change_Code(string sArg_Curr_Code, string sArg_Change_Code)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_PTN_DETAIL SET CUST_ID = " + "'" + sArg_Change_Code + "'" + "   " +
                                                      " WHERE " +
                                                      " CUST_ID = " + "'" + sArg_Curr_Code + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_PTN_Detail(string sArg_Cust_id)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_SALES_PTN_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
