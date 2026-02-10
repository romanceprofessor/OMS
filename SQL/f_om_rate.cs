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
    class f_om_rate
    {
        public static SqlDataReader get_Rate_FCL(string sArg_Rate_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE " + "RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + " ORDER BY SEQ ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Rate_FCL(string sArg_Rate_No, string sArg_Seq)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE " + "RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + " AND " + "SEQ = " + "'" + sArg_Seq + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable search_Rate_FCL()
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;
            sqlText = "SELECT * FROM F_OM_FCL_RATE";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static DataTable search_Rate_FCL(string sArg_POL_ID, string sArg_POD_ID, string sArg_Flag)
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;

            switch (sArg_Flag)
            {
                case "POL":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE POL_ID = '" + sArg_POL_ID + "'";
                    break;
                case "POD":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE POD_ID = '" + sArg_POD_ID + "'";
                    break;
                default:
                    sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE POL_ID = '" + sArg_POL_ID + "' AND POD_ID = '" + sArg_POD_ID + "'";
                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static DataTable search_Rate_FCL(string sArg_Current_DT, string sArg_POL_ID, string sArg_POD_ID, string sArg_Flag,  string sArg_Exp_CHK)
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;

            switch (sArg_Flag)
            {
                case "POL":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                    " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                    " WHERE POL_ID = '" + sArg_POL_ID + "'" +
                                    " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    else
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                    " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                    " WHERE POL_ID = '" + sArg_POL_ID + "'" + " AND " +
                                    " EXP_END_DT >= '" + sArg_Current_DT + "'" +
                                    " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    break;

                case "POD":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                    " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                    " WHERE POD_ID = '" + sArg_POD_ID + "'" +
                                    " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    else
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                    " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                    " WHERE POD_ID = '" + sArg_POD_ID + "'" + "AND " +
                                    " EXP_END_DT   >= '" + sArg_Current_DT + "'" +
                                    " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    break;
                case "ALL":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID + "' AND POD_ID = '" + sArg_POD_ID + "'" +
                                     " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    else
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID + "' AND " +
                                     " POD_ID        = '" + sArg_POD_ID + "'" + "AND " +
                                     " EXP_END_DT   >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    break;
                case "DATE":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A" +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    else
                        sqlText = "SELECT * FROM F_OM_FCL_RATE A" +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE " +
                                     " EXP_END_DT >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID, EXP_START_DT ";
                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static SqlDataReader search_Rate_FCL(string sArg_Current_Date, string sArg_Liner_ID, string sArg_POL_ID, string sArg_POD_ID, string sArg_Flag, string sArg_Expired_CHK,
                                                    string sArg_W_ID, string sArg_Rate_No)
        {
            //=====
            string sqlText = null;

            //=====
            switch (sArg_Flag)
            {
                case "LINER":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.LINER_ID = " + "'" + sArg_Liner_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;
                                   
                case "LINER + POL":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.LINER_ID = " + "'" + sArg_Liner_ID + "'" + " AND " + "A.POL_ID = " + "'" + sArg_POL_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "LINER + POD":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.LINER_ID = " + "'" + sArg_Liner_ID + "'" + " AND " + "A.POD_ID = " + "'" + sArg_POD_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "LINER + POL + POD":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.LINER_ID = " + "'" + sArg_Liner_ID + "'" + " AND " +  "A.POL_ID = " + "'" + sArg_POL_ID + "'" + " AND " + "A.POD_ID = " + "'" + sArg_POD_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "POL":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.POL_ID = " + "'" + sArg_POL_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "POD":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.POD_ID = " + "'" + sArg_POD_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "POL + POD":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID WHERE " +
                                      " A.POL_ID = " + "'" + sArg_POL_ID + "'" + " AND " + " A.POD_ID = " + "'" + sArg_POD_ID + "'" + "   ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " AND " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;

                case "ALL":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE A LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID ";

                    if (sArg_Expired_CHK == "Y") sqlText = sqlText + " WHERE " + "A.EXP_END_DT >= " + "'" + sArg_Current_Date + "'" + "   ";
                    if (sArg_W_ID != "") sqlText = sqlText + " AND " + "A.W_ID = " + "'" + sArg_W_ID + "'" + "   ";
                    if (sArg_Rate_No != "") sqlText = sqlText + " AND " + "A.RATE_NUMBER = " + "'" + sArg_Rate_No + "'" + "   ";

                    sqlText = sqlText + "ORDER BY A.LINER_ID, A.POL_ID, A.POD_ID, A.EXP_END_DT DESC ";

                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable search_Rate_FCL(string sArg_Rate_Number)
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;
            sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static SqlDataReader search_Rate_FCL_1(string sArg_Rate_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_No + "'" + " ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable search_Rate_LCL()
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;
            sqlText = "SELECT * FROM F_OM_LCL_RATE";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static DataTable search_Rate_LCL(string sArg_Current_DT, string sArg_POL_ID, string sArg_POD_ID, string sArg_Flag, string sArg_Exp_CHK)
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;

            switch (sArg_Flag)
            {
                case "POL":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    else
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " + 
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID + "'" + " AND " +
                                     " EXP_END_DT >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    break;

                case "POD":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POD_ID = '" + sArg_POD_ID + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    else
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POD_ID = '" + sArg_POD_ID + "'" + "AND " +
                                     " EXP_END_DT   >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    break;
                case "ALL":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID + "'" + " AND POD_ID = '" + sArg_POD_ID + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    else
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " + 
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE POL_ID = '" + sArg_POL_ID +  "'" + " AND " +
                                     " POD_ID        = '" + sArg_POD_ID + "'" + "AND " +
                                     " EXP_END_DT   >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    break;
                case "DATE":
                    if (sArg_Exp_CHK == "")
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " ORDER BY POL_ID, POD_ID ";
                    else
                        sqlText = "SELECT * FROM F_OM_LCL_RATE A " +
                                     " LEFT OUTER JOIN F_CO_USER B ON A.W_ID = B.USER_ID " +
                                     " WHERE " +
                                     " EXP_END_DT >= '" + sArg_Current_DT + "'" +
                                     " ORDER BY POL_ID, POD_ID ";
                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;
        }

        public static DataTable search_Rate_LCL(string sArg_Rate_Number)
        {
            //=====
            DataTable Rate = new DataTable();
            string sqlText = null;
            sqlText = "SELECT * FROM F_OM_LCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            Rate.Clear();
            Rate.Load(dr);
            return Rate;

        }

        public static string save_Rate_FCL(string sArg_Rate_Number, string sArg_POL_ID, string sArg_POL_Name,
                                           string sArg_POD_ID, string sArg_POD_Name, string sArg_Liner_ID,
                                           string sArg_Liner_Name, string sArg_L_Sales_ID, string sArg_L_SalesMan,
                                           string sArg_Input_Date, string sArg_Partner_ID, string sArg_Partner_Name,
                                           string sArg_Container_20FT, string sArg_Container_40FT, string sArg_Container_40HC,
                                           string sArg_Container_Type, string sArg_Exp_Start_DT, string sArg_Exp_End_DT,
                                           string sArg_Remarks, string sArg_Area_ID, string sArg_Area_Name, string sArg_Nation_ID,
                                           string sArg_Nation_Name, string sArg_SC_Number)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_FCL_RATE ( RATE_NUMBER, POL_ID, POL_NAME, POD_ID, POD_NAME, LINER_ID, " +
                      " LINER_NAME, L_SALES_ID, L_SALESMAN, INPUT_DATE, PARTNER_ID, PARTNER_NAME, CNTR_20FT, CNTR_40FT, " +
                      " CNTR_40HC, CNTR_TYPE, EXP_START_DT, EXP_END_DT, REMARKS, AREA_ID, AREA_NAME, NATION_ID, " +
                      " NATION_NAME, SC_NUMBER, W_ID, W_DT) VALUES ( " +
                        "'" + sArg_Rate_Number + "'" + " , " +
                        "'" + sArg_POL_ID + "'" + " , " +
                        "'" + sArg_POL_Name + "'" + " , " +
                        "'" + sArg_POD_ID + "'" + " , " +
                        "'" + sArg_POD_Name + "'" + " , " +
                        "'" + sArg_Liner_ID + "'" + " , " +
                        "'" + sArg_Liner_Name + "'" + " , " +
                        "'" + sArg_L_Sales_ID + "'" + " , " +
                        "'" + sArg_L_SalesMan + "'" + " , " +
                        "'" + sArg_Input_Date + "'" + " , " +
                        "'" + sArg_Partner_ID + "'" + " , " +
                        "'" + sArg_Partner_Name + "'" + " , " +
                        "'" + sArg_Container_20FT + "'" + " , " +
                        "'" + sArg_Container_40FT + "'" + " , " +
                        "'" + sArg_Container_40HC + "'" + " , " +
                        "'" + sArg_Container_Type + "'" + " , " +
                        "'" + sArg_Exp_Start_DT + "'" + " , " +
                        "'" + sArg_Exp_End_DT + "'" + " , " +
                        "'" + sArg_Remarks + "'" + " , " +
                        "'" + sArg_Area_ID + "'" + " , " +
                        "'" + sArg_Area_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'" + sArg_SC_Number + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "SAVE";

        }

        public static string save_Rate_FCL(string sArg_Rate_Number,    string sArg_POL_ID,         string sArg_POL_Name,
                                           string sArg_POD_ID,         string sArg_POD_Name,       string sArg_Liner_ID,
                                           string sArg_Liner_Name,     string sArg_L_Sales_ID,     string sArg_L_SalesMan_Name,
                                           string sArg_Container_20FT, string sArg_Container_40FT, string sArg_Container_40HC,
                                           string sArg_Container_Type, string sArg_Exp_Start_DT,   string sArg_Exp_End_DT,
                                           string sArg_SC_Number,      string sArg_Rate_Kind,      string sArg_PTN_ID,            string sArg_PTN_Name,
                                           string sArg_Remarks,        string sArg_Input_Date)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_FCL_RATE ( RATE_NUMBER,  POL_ID,     POL_NAME,  POD_ID,     POD_NAME,   LINER_ID,     LINER_NAME," +
                                                 " L_SALES_ID,   L_SALESMAN, CNTR_20FT, CNTR_40FT,  CNTR_40HC,  CNTR_TYPE,    " +
                                                 " EXP_START_DT, EXP_END_DT, SC_NUMBER, RATE_KIND,  PARTNER_ID, PARTNER_NAME, REMARKS,    INPUT_DATE, W_ID,      W_DT " +
                                                 " ) VALUES ( " +
                        "'" + sArg_Rate_Number + "'" + " , " +
                        "'" + sArg_POL_ID + "'" + " , " +
                        "'" + sArg_POL_Name + "'" + " , " +
                        "'" + sArg_POD_ID + "'" + " , " +
                        "'" + sArg_POD_Name + "'" + " , " +
                        "'" + sArg_Liner_ID + "'" + " , " +
                        "'" + sArg_Liner_Name + "'" + " , " +

                        "'" + sArg_L_Sales_ID + "'" + " , " +
                        "'" + sArg_L_SalesMan_Name + "'" + " , " +
                        "'" + sArg_Container_20FT + "'" + " , " +
                        "'" + sArg_Container_40FT + "'" + " , " +
                        "'" + sArg_Container_40HC + "'" + " , " +
                        "'" + sArg_Container_Type + "'" + " , " +

                        "'" + sArg_Exp_Start_DT + "'" + " , " +
                        "'" + sArg_Exp_End_DT + "'" + " , " +
                        "'" + sArg_SC_Number + "'" + " , " +
                        "'" + sArg_Rate_Kind + "'" + " , " +
                        "'" + sArg_PTN_ID + "'" + " , " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Remarks + "'" + " , " +                        
                        "'" + sArg_Input_Date + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string save_Rate_FCL(string sArg_Rate_Number, string sArg_Seq, string sArg_POL_ID, string sArg_POL_Name, string sTS_1_Code, string TS_1_Name,
                                           string sTS_2_Code, string TS_2_Name, string sArg_POD_ID, string sArg_POD_Name, 
                                           string sArg_Liner_ID,string sArg_Liner_Name, string sArg_L_Sales_ID, string sArg_L_SalesMan_Name,
                                           string sArg_Container_20FT, string sArg_Container_40FT, string sArg_Container_40HC,
                                           string sArg_Container_Type, string sArg_Exp_Start_DT, string sArg_Exp_End_DT,
                                           string sArg_SC_Number, string sArg_Rate_Kind, string sArg_PTN_ID, string sArg_PTN_Name, string sArg_Console_ID, string sArg_Console_Name,
                                           string sArg_Remarks, string sArg_Input_Date)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_FCL_RATE ( RATE_NUMBER,  SEQ,          POL_ID,       POL_NAME,   TS_1_CODE,  TS_1_NAME,  TS_2_CODE,  TS_2_NAME, " +
                                                 " POD_ID,       POD_NAME,     LINER_ID,     LINER_NAME, L_SALES_ID, L_SALESMAN, CNTR_20FT,  CNTR_40FT, " + 
                                                 " CNTR_40HC,    CNTR_TYPE,    EXP_START_DT, EXP_END_DT, SC_NUMBER,  RATE_KIND,  PARTNER_ID, PARTNER_NAME, " +
                                                 " CONSOLE_ID,   CONSOLE_NAME, REMARKS,      INPUT_DATE, W_ID,       W_DT " +
                                                 " ) VALUES ( " +
                        "'" + sArg_Rate_Number + "'" + " , " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_POL_ID + "'" + " , " +
                        "'" + sArg_POL_Name + "'" + " , " +
                        "'" + sTS_1_Code + "'" + " , " +
                        "'" + TS_1_Name + "'" + " , " +
                        "'" + sTS_2_Code + "'" + " , " +
                        "'" + TS_2_Name + "'" + " , " +

                        "'" + sArg_POD_ID + "'" + " , " +
                        "'" + sArg_POD_Name + "'" + " , " +
                        "'" + sArg_Liner_ID + "'" + " , " +
                        "'" + sArg_Liner_Name + "'" + " , " +
                        "'" + sArg_L_Sales_ID + "'" + " , " +
                        "'" + sArg_L_SalesMan_Name + "'" + " , " +
                        "'" + sArg_Container_20FT + "'" + " , " +
                        "'" + sArg_Container_40FT + "'" + " , " +

                        "'" + sArg_Container_40HC + "'" + " , " +
                        "'" + sArg_Container_Type + "'" + " , " +
                        "'" + sArg_Exp_Start_DT + "'" + " , " +
                        "'" + sArg_Exp_End_DT + "'" + " , " +
                        "'" + sArg_SC_Number + "'" + " , " +
                        "'" + sArg_Rate_Kind + "'" + " , " +
                        "'" + sArg_PTN_ID + "'" + " , " +
                        "'" + sArg_PTN_Name + "'" + " , " +

                        "'" + sArg_Console_ID + "'" + " , " +
                        "'" + sArg_Console_Name + "'" + " , " +
                        "'" + sArg_Remarks + "'" + " , " +
                        "'" + sArg_Input_Date + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string save_Rate_LCL(string sArg_Rate_Number,       string sArg_POL_ID,          string sArg_POL_Name,
                                           string sArg_POD_ID,            string sArg_POD_Name,        string sArg_Console_ID,
                                           string sArg_Console_Name,      string sArg_Partner_ID,      string sArg_Partner_Name,
                                           string sArg_Freight_Charge,    string sArg_Inland_Port_ID,  string sArg_Inland_Port_Name,
                                           string sArg_Inland_ID,         string sArg_Inland_Name,     string sArg_Inland_Charge,
                                           string sArg_EXP_END_DT,        string sArg_REMARKS,         string sArg_Area_ID,           string sArg_Area_Name,
                                           string sArg_Nation_ID,         string sArg_Nation_Name)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "INSERT INTO F_OM_LCL_RATE ( RATE_NUMBER, POL_ID, POL_NAME, POD_ID, POD_NAME, CONSOLE_ID, " +
                      " CONSOLE_NAME, PARTNER_ID, PARTNER_NAME, FREIGHT_CHARGE, INLAND_PORT_ID, INLAND_PORT_NAME, INLAND_ID, INLAND_NAME, " +
                      " INLAND_CHARGE, EXP_END_DT, REMARKS, AREA_ID, AREA_NAME, NATION_ID, NATION_NAME, W_ID, W_DT " +
                      ") VALUES ( " +
                        "'" + sArg_Rate_Number + "'" + " , " +
                        "'" + sArg_POL_ID + "'" + " , " +
                        "'" + sArg_POL_Name + "'" + " , " +
                        "'" + sArg_POD_ID + "'" + " , " +
                        "'" + sArg_POD_Name + "'" + " , " +
                        "'" + sArg_Console_ID + "'" + " , " +
                        "'" + sArg_Console_Name + "'" + " , " +
                        "'" + sArg_Partner_ID + "'" + " , " +
                        "'" + sArg_Partner_Name + "'" + " , " +
                        "'" + sArg_Freight_Charge.Replace(",", "") + "'" + " , " +
                        "'" + sArg_Inland_Port_ID + "'" + " , " +
                        "'" + sArg_Inland_Port_Name + "'" + " , " +
                        "'" + sArg_Inland_ID + "'" + " , " +
                        "'" + sArg_Inland_Name + "'" + " , " +
                        "'" + sArg_Inland_Charge.Replace(",", "") + "'" + " , " +
                        "'" + sArg_EXP_END_DT + "'" + " , " +
                        "'" + sArg_REMARKS + "'" + " , " +
                        "'" + sArg_Area_ID + "'" + " , " +
                        "'" + sArg_Area_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "SAVE";

        }

        public static string delete_Rate(string sArg_Rate_Number, string sArg_Rate_Type)
        {
            //=====
            string sqlText = null;
            string Rate_Type = sArg_Rate_Type;

            //=====
            switch ( Rate_Type )
            {
                case "FCL":
                    sqlText = "DELETE FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";
                    break;
                case "LCL":
                    sqlText = "DELETE FROM F_OM_LCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";
                    break;
            }

            //=====
            Common.DataReaderExcInsertUpdate(sqlText);
            return "DELETE";
        }

        public static string delete_FCL_Rate(string sArg_Rate_Number)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_FCL_Rate(string sArg_Rate_Number, string sArg_Rate_Seq)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'" + " AND " + "SEQ = " + "'" + sArg_Rate_Seq + "'";
            
            Common.DataReaderExcInsertUpdate(sqlText);
            
            return "DELETE";
        }

        public static string check_Data(string sArg_Rate_Number, string sArg_Rate_Type)
        {
            //=====
            string sqlText = null;
            string chkData = null;
            string Rate_Type = sArg_Rate_Type;

            //=====
            switch (Rate_Type)
            {
                case "FCL":
                    sqlText = "SELECT * FROM F_OM_FCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";
                    break;
                case "LCL":
                    sqlText = "SELECT * FROM F_OM_LCL_RATE WHERE RATE_NUMBER = '" + sArg_Rate_Number + "'";
                    break;
            }
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            //=====
            if (dr.HasRows) chkData = "Y";
            else chkData = "N";
            dr.Close();

            return chkData;
        }


     }

      
}
