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
    class f_om_sales_detail
    {
        public static SqlDataReader get_Sales_Detail()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_SALES_DETAIL ORDER BY SALES_ID, CUST_ID, SALES_DT ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail(string sArg_Cust_id)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail(string sArg_Cust_id, string sArg_Sales_No, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'" + " AND " + "SALES_NO = " + "'" + sArg_Sales_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



        public static SqlDataReader get_Sales_Detail(string sArg_Cust_id, string sArg_Flag, string sArg_Temp, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Flag == "")
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'" + " ORDER BY SALES_NO ASC ";    //===== Default
            else
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'" + " ORDER BY SHIP_TYPE ASC, SHIP_GUBUN ASC, SALES_TYPE ASC ";    //===== Sort 

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_1(string sArg_Date_1, string sArg_Date_2, string sArg_User_ID_List, string sArg_DBO_Set)
        {
            //=====
            string sqlText = "";

            //=====
            if (sArg_User_ID_List == "")
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + "   " +
                                                               " ORDER BY SALES_ID  ASC, CUST_ID  ASC, SALES_NO ASC ";

            if (sArg_User_ID_List != "")
                sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE (SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + " ) " + " AND " +
                                                                " SALES_ID IN " + "(" + sArg_User_ID_List + ")" +  "   " +                                                                  
                                                                " ORDER BY SALES_ID  ASC, CUST_ID  ASC, SALES_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_2(string sArg_Date_1, string sArg_Date_2, string sArg_Cust_id, string sArg_DBO_Set)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE (SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + " ) " + " AND " +
                                                            " CUST_ID   = " + "'" + sArg_Cust_id + "'" + "   " +
                                                            " ORDER BY SALES_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_VNM(string sArg_Cust_id, string sArg_Flag, string sArg_Temp)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Flag == "")
                sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'" + " ORDER BY SALES_NO ASC ";    //===== Default
            else
                sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE CUST_ID = " + "'" + sArg_Cust_id + "'" + " ORDER BY SHIP_TYPE ASC, SHIP_GUBUN ASC, SALES_TYPE ASC ";    //===== Sort 

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_1_VNM(string sArg_Date_1, string sArg_Date_2, string sArg_User_ID_List)
        {
            //=====
            string sqlText = "";

            //=====
            if (sArg_User_ID_List == "")
                sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + "   " +
                                                               " ORDER BY SALES_ID  ASC, CUST_ID  ASC, SALES_NO ASC ";

            if (sArg_User_ID_List != "")
                sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE (SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + " ) " + " AND " +
                                                                " SALES_ID IN " + "(" + sArg_User_ID_List + ")" + "   " +
                                                                " ORDER BY SALES_ID  ASC, CUST_ID  ASC, SALES_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_2_VNM(string sArg_Date_1, string sArg_Date_2, string sArg_Cust_id)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE (SALES_DT >= " + "'" + sArg_Date_1 + "'" + " AND " + "SALES_DT <= " + "'" + sArg_Date_2 + "'" + " ) " + " AND " +
                                                            " CUST_ID   = " + "'" + sArg_Cust_id + "'" + "   " +
                                                            " ORDER BY SALES_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Nevenue_SUM(string sArg_YYYY_Month, string sArg_Sales_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT SUM(CAST(NET_REVENUE AS INT)) FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE " +
                                             " SUBSTRING(SALES_DT, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Nevenue_SUM_VNM(string sArg_YYYY_Month, string sArg_Sales_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT SUM(CAST(NET_REVENUE AS INT)) FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE " +
                                             " SUBSTRING(SALES_DT, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Count(string sArg_YYYY_Month, string sArg_Sales_ID, string sArg_Title, string sArg_DBO_Set)
        {
            //=====
            string sqlText = "";

            //=====
            if (sArg_Title.ToUpper() == "SALES LEAD")
            {
                sqlText = "SELECT COUNT(SALES_TYPE) FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE " +
                                                 " SUBSTRING(SALES_DT, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                 " SALES_TYPE = 'L' ";
            }

            if (sArg_Title.ToUpper() == "QUOTATION")
            {
                sqlText = "SELECT COUNT(QUOTATION) FROM " + sArg_DBO_Set + "F_OM_SALES_DETAIL WHERE " +
                                                 " SUBSTRING(QUOTATION_DATE, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                 " QUOTATION = 'Y' ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Count_VNM(string sArg_YYYY_Month, string sArg_Sales_ID, string sArg_Title)
        {
            //=====
            string sqlText = "";

            //=====
            if (sArg_Title.ToUpper() == "SALES LEAD")
            {
                sqlText = "SELECT COUNT(SALES_TYPE) FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE " +
                                                 " SUBSTRING(SALES_DT, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                 " SALES_TYPE = 'L' ";
            }

            if (sArg_Title.ToUpper() == "QUOTATION")
            {
                sqlText = "SELECT COUNT(QUOTATION) FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE " +
                                                 " SUBSTRING(QUOTATION_DATE, 1, 6) = " + "'" + sArg_YYYY_Month + "'" + " AND " + "SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                 " QUOTATION = 'Y' ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Transition(string sArg_Sales_ID, string sArg_DBO_Set)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM "+sArg_DBO_Set+"F_OM_SALES_DETAIL WHERE " +
                                                     " SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                     " TRANSITION = 'Y' AND (FAIL IS NULL OR FAIL = '') ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Detail_Transition_VNM(string sArg_Sales_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM FLOGIS_VNM.DBO.F_OM_SALES_DETAIL WHERE " +
                                                     " SALES_ID = " + "'" + sArg_Sales_ID + "'" + " AND " +
                                                     " TRANSITION = 'Y' AND (FAIL IS NULL OR FAIL = '') ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Sales_Detail(string sArg_Cust_id,    string sArg_Sales_No, string sArg_Ship_Type, string sArg_Ship_Gubun, string sArg_Sales_Type,
                                               string sArg_Sales_Area, string sArg_Volume,   string sArg_Net_Reve,  string sArg_Quo,        string sArg_Quo_Date,
                                               string sArg_Tran,       string sArg_Need,     string sArg_Fail,      string sArg_Finish,     string sArg_Sales_ID,
                                               string sArg_Remark)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_SALES_DETAIL (CUST_ID,    SALES_NO, SHIP_TYPE,   SHIP_GUBUN, SALES_TYPE, " +
                                                     "SALES_AREA, VOLUME,   NET_REVENUE, QUOTATION,  QUOTATION_DATE, " +
                                                     "TRANSITION, NEED,     FAIL,        FINISH,     SALES_DT,       SALES_ID, REMARK " +
                            ") VALUES ( " +
                            "'" + sArg_Cust_id + "'" + " , " +
                            "'" + sArg_Sales_No + "'" + " , " +
                            "'" + sArg_Ship_Type + "'" + " , " +
                            "'" + sArg_Ship_Gubun + "'" + " , " +
                            "'" + sArg_Sales_Type + "'" + " , " +

                            "'" + sArg_Sales_Area + "'" + " , " +
                            "'" + sArg_Volume + "'" + " , " +
                            "'" + sArg_Net_Reve + "'" + " , " +
                            "'" + sArg_Quo + "'" + " , " +
                            "'" + sArg_Quo_Date + "'" + " , " +

                            "'" + sArg_Tran + "'" + " , " +
                            "'" + sArg_Need + "'" + " , " +
                            "'" + sArg_Fail + "'" + " , " +
                            "'" + sArg_Finish + "'" + " , " +
                            "'" + Common.comVarUserDate + "'" + " , " +
                            "'" + sArg_Sales_ID + "'" + " , " +
                            "'" + sArg_Remark + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Sales_Detail(string sArg_Cust_id,    string sArg_Sales_No, string sArg_Ship_Type, string sArg_Ship_Gubun, string sArg_Sales_Type,
                                                 string sArg_Sales_Area, string sArg_Volume,   string sArg_Net_Reve,  string sArg_Quo,        string sArg_Quo_Date,
                                                 string sArg_Tran,       string sArg_Need,     string sArg_Fail,      string sArg_Finish,     string sArg_Sales_ID,
                                                 string sArg_Remark)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_DETAIL SET SHIP_TYPE      = " + "'" + sArg_Ship_Type + "'" + " , " +
                                                  " SHIP_GUBUN     = " + "'" + sArg_Ship_Gubun + "'" + " , " +
                                                  " SALES_TYPE     = " + "'" + sArg_Sales_Type + "'" + " , " +
                                                  " SALES_AREA     = " + "'" + sArg_Sales_Area + "'" + " , " +
                                                  " VOLUME         = " + "'" + sArg_Volume + "'" + " , " +
                                                  " NET_REVENUE    = " + "'" + sArg_Net_Reve + "'" + " , " +
                                                  " QUOTATION      = " + "'" + sArg_Quo + "'" + " , " +
                                                  " QUOTATION_DATE = " + "'" + sArg_Quo_Date + "'" + " , " +
                                                  " TRANSITION     = " + "'" + sArg_Tran + "'" + " , " +
                                                  " NEED           = " + "'" + sArg_Need + "'" + " , " +
                                                  " FAIL           = " + "'" + sArg_Fail + "'" + " , " +
                                                  " FINISH         = " + "'" + sArg_Finish + "'" + " , " +
                                                  " SALES_ID       = " + "'" + sArg_Sales_ID + "'" + " , " +
                                                  " REMARK         = " + "'" + sArg_Remark + "'" + "   " +
                                                  " WHERE " +
                                                  " CUST_ID        = " + "'" + sArg_Cust_id + "'" + " AND " +
                                                  " SALES_NO       = " + "'" + sArg_Sales_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Sales_No(string sArg_Sales_No, string sArg_Sales_No_Count)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_DETAIL SET BOOKING_COUNT = " + "'" + sArg_Sales_No_Count + "'" + "   " +
                                                  " WHERE " +
                                                  " SALES_NO      = " + "'" + sArg_Sales_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Detail_Change_Code(string sArg_Curr_Code, string sArg_Change_Code)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_DETAIL SET CUST_ID = " + "'" + sArg_Change_Code + "'" + "   " +
                                                  " WHERE " +
                                                  " CUST_ID = " + "'" + sArg_Curr_Code + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Detail_Transition(string sArg_Cust_id, string sArg_Sales_No, string sArg_YN)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_OM_SALES_DETAIL SET TRANSITION = " + "'" + sArg_YN + "'" + "   " + 
                                                  " WHERE " +
                                                  " CUST_ID    = " + "'" + sArg_Cust_id + "'" + " AND " +
                                                  " SALES_NO   = " + "'" + sArg_Sales_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Sales_Detail_Quotation(string sArg_Sales_No, string sArg_Quotation_No, string sArg_Quotation_YN, string sArg_Quotation_DT)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "UPDATE F_OM_SALES_DETAIL SET QUOTATION = " + "'" + sArg_Quotation_YN + "'" + " , " +
                                                  " QUOTATION_DATE = " + "'" + sArg_Quotation_DT.Replace("-", "").Replace("_", "") + "'" + " , " +
                                                  " QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'" + "  " +

                                                  " WHERE " +
                                                  " SALES_NO = " + "'" + sArg_Sales_No.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Sales_Detail(string sArg_Cust_id)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "DELETE FROM F_OM_SALES_DETAIL WHERE " +
                                "CUST_ID  = " + "'" + sArg_Cust_id + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Sales_Detail(string sArg_Cust_id, string sArg_Sales_No)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "DELETE FROM F_OM_SALES_DETAIL WHERE " +
                                "CUST_ID  = " + "'" + sArg_Cust_id + "'" + " AND " +
                                "SALES_NO = " + "'" + sArg_Sales_No + "'";
                            

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string check_Sales_Detail_Quotation(string sArg_Sales_No, string sArg_Quotation_No, string sArg_Flag)
        {
            //=====
            string sCheck_Quotation = "";
            string sqlText = "";

            switch (sArg_Flag)
            {
                case "BLANK":
                    sqlText = "SELECT QUOTATION, QUOTATION_DATE FROM F_OM_SALES_DETAIL WHERE SALES_NO = " + "'" + sArg_Sales_No.Trim() + "'" +
                                                                           " AND " + " QUOTATION = ''" + " AND " + " QUOTATION_DATE = ''";
                    break;
                case "EXIST":
                    sqlText = "SELECT SALES_NO FROM F_OM_SALES_DETAIL WHERE SALES_NO = " + "'" + sArg_Sales_No.Trim() + "'" +
                                                                      " AND QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'";
                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                sCheck_Quotation = "Y";
            }
            else
            {
                sCheck_Quotation = "";
            }

            return sCheck_Quotation;
        }
    }
}
