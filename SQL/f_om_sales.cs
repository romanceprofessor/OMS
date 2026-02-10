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
    class f_om_sales
    {
        public static SqlDataReader get_Sales(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales(string sArg_Date, string sArg_User_ID, string sArg_Cust_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_SALES_MEETING WHERE CUST_ID = '" + sArg_Cust_ID + "' AND M_DATE = '" + sArg_Date + "' AND sales_id ='" + sArg_User_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_VNM(string sArg_Cust_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Sales_1(string sArg_DBO_Set)
        {
            //=====
            DataTable dt_Sales_1 = new DataTable();

            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES WHERE TEMP_CODE = 'Y' ORDER BY CUST_ID ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Sales_1.Clear();
            dt_Sales_1.Load(dr);

            return dt_Sales_1;
        }

        public static DataTable get_Sales_2(string sArg_DBO_Set)
        {
            //=====
            DataTable dt_Sales_1 = new DataTable();

            //=====
            string sqlText;

            //=====
            sqlText = "SELECT cust_id, CUST_NAME AS cust_kname FROM " + sArg_DBO_Set + "F_OM_SALES WHERE CUST_ID IN (SELECT CUST_ID FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL GROUP BY CUST_ID)";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Sales_1.Clear();
            dt_Sales_1.Load(dr);

            return dt_Sales_1;
        }

        public static SqlDataReader get_Sales_3(string sArg_DBO_Set, string sArg_Inter_Cust_Flag)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES WHERE INTER_CUSTOMER = " + "'" + sArg_Inter_Cust_Flag + "'" + " ORDER BY CUST_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Sales_Foreign(string sArg_DBO_Set)
        {
            //=====
            DataTable dt_Sales_1 = new DataTable();

            //=====
            string sqlText;

            //=====
            sqlText = "SELECT cust_id, CUST_NAME AS cust_kname FROM " + sArg_DBO_Set + "F_OM_SALES WHERE CUST_ID IN (SELECT CUST_ID FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL GROUP BY CUST_ID)";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Sales_1.Clear();
            dt_Sales_1.Load(dr);

            return dt_Sales_1;
        }

        public static string save_Sales(string sArg_Cust_id,   string sArg_Cust_Kname, string sArg_Temp_Code,  string sArg_Info_Check, string sArg_Cust_PIC,  
                                        string sArg_Item_Code, string sArg_Item_Name,  string sArg_Sales_Code, string sArg_Sales_Name)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_SALES ( CUST_ID,  CUST_NAME, TEMP_CODE, INFO_CHECK, CUST_PIC, " +
                                               "ITEM_ID,  ITEM_NAME, SALES_ID,  SALES_NAME, " +
                                               "SALES_DT, W_ID,      W_DT " +
                            ") VALUES ( " +
                            "'" + sArg_Cust_id + "'" + " , " +
                            "'" + sArg_Cust_Kname + "'" + " , " +
                            "'" + sArg_Temp_Code + "'" + " , " +
                            "'" + sArg_Info_Check + "'" + " , " +
                            "'" + sArg_Cust_PIC + "'" + " , " +

                            "'" + sArg_Item_Code + "'" + " , " +
                            "'" + sArg_Item_Name + "'" + " , " +
                            "'" + sArg_Sales_Code + "'" + " , " +
                            "'" + sArg_Sales_Name + "'" + " , " +

                            "'" + Common.comVarUserDate + "'" + " , " +
                            "'" + Common.comVarUserID + "'" + " , " +
                            "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Sales(string sArg_Cust_id,   string sArg_Cust_Kname, string sArg_Temp_Code,  string sArg_Info_Check, string sArg_Cust_PIC,
                                          string sArg_Item_Code, string sArg_Item_Name,  string sArg_Sales_Code, string sArg_Sales_Name)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES SET CUST_NAME  = " + "'" + sArg_Cust_Kname + "'" + " , " +
                                            "TEMP_CODE  = " + "'" + sArg_Temp_Code + "'" + " , " +
                                            "INFO_CHECK  = " + "'" + sArg_Info_Check + "'" + " , " +
                                            "CUST_PIC   = " + "'" + sArg_Cust_PIC + "'" + " , " +

                                            "ITEM_ID    = " + "'" + sArg_Item_Code + "'" + " , " +
                                            "ITEM_NAME  = " + "'" + sArg_Item_Name + "'" + " , " +
                                            "SALES_ID   = " + "'" + sArg_Sales_Code + "'" + " , " +
                                            "SALES_NAME = " + "'" + sArg_Sales_Name + "'" + " , " + 
                                           
                                            "W_ID       = " + "'" + Common.comVarUserID + "'" + " , " +
                                            "W_DT       = " + "'" + Common.comVarUserDate + "'" + "   " +
                                            "WHERE " +
                                            "CUST_ID    = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Change_Code(string sArg_Curr_Code, string sArg_Change_Code, string sArg_Change_Name)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES SET CUST_ID   = " + "'" + sArg_Change_Code + "'" + " , " +
                                           " CUST_NAME = " + "'" + sArg_Change_Name + "'" + " , " +
                                           " TEMP_CODE = " + "'" + "N" + "'" + " , " +
                                           " W_ID      = " + "'" + Common.comVarUserID + "'" + " , " +
                                           " W_DT      = " + "'" + Common.comVarUserDate + "'" + "   " +
                                           " WHERE " +
                                           " CUST_ID   = " + "'" + sArg_Curr_Code + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Interest_Customer(string sArg_Cust_id, string sArg_Flag)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES SET INTER_CUSTOMER = " + "'" + sArg_Flag + "'" + "   " +
                                                  " WHERE     " +
                                                  " CUST_ID = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Sales(string sArg_Cust_id)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_SALES WHERE CUST_ID = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }



        public static SqlDataReader get_SalesMeeting_search(string sArg_Cust_ID, string sStartDate, string sEndDate, string sSalesMan, string sKeyword)
        {
            string sqlText;
            string subSQLCustID  = " WHERE CUST_ID != '' ";
            string subSQLDate    = "";
            string subSQLsales   = "";
            string subSQLKeyword = "";

            if (sArg_Cust_ID != "") subSQLCustID = "WHERE CUST_ID='" + sArg_Cust_ID + "'";

            if ((sStartDate != "" && sEndDate != "")) subSQLDate = "AND (M_DATE >= '" + sStartDate + "' and M_DATE <= '" + sEndDate + "' )";

            if (sSalesMan != "ALL") subSQLsales = "AND sales_id='" + sSalesMan + "'";

            if (sKeyword != "") subSQLKeyword = "AND m_contents LIKE '%" + sKeyword + "%'";


            sqlText = "SELECT top 1000 * FROM F_OM_SALES_MEETING  " + subSQLCustID + subSQLDate + subSQLsales + subSQLKeyword
                    +  "order by m_date desc";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string get_SalesMeeting_UPDATE(string sArg_Date, string sArg_User_ID, string sArg_Cust_ID, string sArg_Txt)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_MEETING SET m_contents   = " + "'" + sArg_Txt + "'" + "  " +
                                             //  " M_DATE      = " + "'" + sArg_Date + "'" + "   " +
                                               " WHERE " +
                                               " M_DATE    = " + "'" + sArg_Date + "' AND " +
                                               " sales_id  = " + "'" + sArg_User_ID + "' AND " +
                                               " CUST_ID   = " + "'" + sArg_Cust_ID + "'  ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }


    }
}
