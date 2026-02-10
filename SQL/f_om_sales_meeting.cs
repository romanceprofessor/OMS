using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_sales_meeting
    {
        public static SqlDataReader get_View_Check(string sArg_Cust_ID, string sArg_M_Date, string sArg_User, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID= '" + sArg_Cust_ID + "' AND M_DATE= '" + sArg_M_Date + "' AND VIEW_CHECK LIKE " + "'" + "%" + sArg_User + "%" + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //=====
        public static SqlDataReader get_Sales_Meeting(string sArg_CustID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " ORDER BY M_DATE DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Meeting(string sArg_CustID, string sArg_Meet_Date, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " AND " +
                                                            " M_DATE  = " + "'" + sArg_Meet_Date + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static SqlDataReader get_Sales_Meeting_1(string sArg_CustID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING A, " + sArg_DBO_Set + "F_OM_SALES B WHERE A.CUST_ID = B.CUST_ID AND " +
                                                                            " A.CUST_ID = " + "'" + sArg_CustID + "'" + " ORDER BY M_DATE DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Meeting_Count(string sArg_YYYY_Month, string sArg_Sales_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT COUNT(*) FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE " +
                                     " SUBSTRING(M_DATE, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Meeting_1(string sArg_Meet_Date_1, string sArg_Meet_Date_2, string sArg_Sales_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Sales_ID == "")
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING A, " + sArg_DBO_Set + "F_OM_SALES B WHERE A.CUST_ID = B.CUST_ID AND " +
                                                                               " (A.M_DATE >= " + "'" + sArg_Meet_Date_1 + "'" + " AND " + "A.M_DATE <= " + "'" + sArg_Meet_Date_2 + "'" + ") " +
                                                                               "  ORDER BY A.M_DATE DESC, A.SALES_ID ASC, A.CUST_ID ASC";
            else
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING A, " + sArg_DBO_Set + "F_OM_SALES B WHERE A.CUST_ID = B.CUST_ID AND " +
                                                                               " (A.M_DATE >= " + "'" + sArg_Meet_Date_1 + "'" + " AND " + "A.M_DATE <= " + "'" + sArg_Meet_Date_2 + "'" + ") " + " AND " +
                                                                               "  A.SALES_ID IN " + "(" + sArg_Sales_ID + ") " +
                                                                               "  ORDER BY A.M_DATE DESC, A.SALES_ID ASC, A.CUST_ID ASC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cust_Meeting(string sArg_Meet_Date_1, string sArg_Meet_Date_2, string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT TOP 1 * FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " +
                                                                                     " (M_DATE >= " + "'" + sArg_Meet_Date_1 + "'" + " AND " + "M_DATE <= " + "'" + sArg_Meet_Date_2 + "'" + ") " +
                                                                                     "  ORDER BY M_DATE DESC ";
            
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Meeting_Write_List(string sArg_CustID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT DISTINCT sales_id FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //=====
        public static string save_Sales_Meeting(string sArg_CustID, string sArg_Meet_Date, string sArg_Contents, string sArg_Sales_ID, string sArg_Info_Check)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_SALES_MEETING ( CUST_ID, M_DATE, M_CONTENTS, INFO_CHECK, SALES_ID, VIEW_CHECK " +
                                " ) VALUES ( " +
                                "'" + sArg_CustID + "'" + " , " +
                                "'" + sArg_Meet_Date + "'" + " , " +
                                "'" + sArg_Contents + "'" + "  , " +
                                "'" + sArg_Info_Check + "'" + "  , " +
                                "'" + sArg_Sales_ID + "'" + "  ,  " +
                                "'" + "" + "'" + "    " +
                                " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Sales_Meeting(string sArg_CustID, string sArg_Meet_Date, string sArg_Related_User_List)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_SALES_MEETING SET RELATED_USER = " + "'" + sArg_Related_User_List + "'" + "   " +
                                                   " WHERE " +
                                                   " CUST_ID      = " + "'" + sArg_CustID + "'" + " AND " +
                                                   " M_DATE       = " + "'" + sArg_Meet_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Meeting(string sArg_CustID, string sArg_Meet_Date, string sArg_Contents, string sArg_Sales_ID, string sArg_Info_Check)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_SALES_MEETING SET M_CONTENTS = " + "'" + sArg_Contents + "'" + " , " +
                                                   " INFO_CHECK   = " + "'" + sArg_Info_Check + "'" + " ,  " +
                                                   " SALES_ID   = " + "'" + sArg_Sales_ID + "'" + "   " +
                                                   " WHERE " +
                                                   " CUST_ID    = " + "'" + sArg_CustID + "'" + " AND " +
                                                   " M_DATE     = " + "'" + sArg_Meet_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Meeting_Change_Code(string sArg_Curr_Code, string sArg_Change_Code)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_SALES_MEETING SET CUST_ID = " + "'" + sArg_Change_Code + "'" + "   " +
                                                   " WHERE " +
                                                   " CUST_ID = " + "'" + sArg_Curr_Code + "'"; 

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Meeting_View_Check(string sArg_Cust_ID, string sArg_M_Date, string sArg_UserID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;
            string sStr_Users;
            string sReturn_Result;
            string sCHK;

            sqlText = "SELECT VIEW_CHECK FROM " + sArg_DBO_Set + "F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " + "M_DATE = '" + sArg_M_Date + "' AND VIEW_CHECK NOT LIKE '%" + sArg_UserID + "%' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            sStr_Users = "";
            sCHK = "";
            if (dr.HasRows)
            {
                dr.Read();
                sStr_Users = dr["VIEW_CHECK"].ToString();
                sCHK = "Y";
            }
            dr.Close();

            sReturn_Result = "";
            if (sCHK == "Y")
            {
                sqlText = "UPDATE " + sArg_DBO_Set + "F_OM_SALES_MEETING SET VIEW_CHECK = " + "'" + sStr_Users + " " + sArg_UserID + "'" + " " +
                                 "WHERE CUST_ID = " + "'" + sArg_Cust_ID + "'" + " AND " + "M_DATE = '" + sArg_M_Date + "' ";

                Common.DataReaderExcInsertUpdate(sqlText);

                sReturn_Result = "USER UPDATE";
            }

            return sReturn_Result;
        }

        public static string delete_Sales_Meeting(string sArg_CustID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Sales_Meeting(string sArg_CustID, string sArg_Meet_Date)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " AND " + " M_DATE  = " + "'" + sArg_Meet_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Sales_Meeting2(string sDate, string sUserid, string sCustid)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_SALES_MEETING WHERE CUST_ID = " + "'" + sCustid + "'" + " AND " + " M_DATE  = " + "'" + sDate + "'  AND " + " sales_id  = " + "'" + sUserid + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static SqlDataReader get_Sales_Meeting2(string sDate, string sUserid, string sCustid)
        {
            string sqlText = "SELECT top 1 * FROM F_OM_SALES_MEETING  WHERE CUST_ID= '" + sCustid + "' AND SALES_ID= '" + sUserid + "' AND M_DATE= '" + sDate + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
