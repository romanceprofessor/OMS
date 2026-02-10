using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;

using OMS.Form;
using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_sales_sop
    {
        public static SqlDataReader get_Sales_SOP(string sArg_Sales_No)
        {
            string sqlText = null;

            sqlText = "SELECT * FROM F_OM_SALES_SOP WHERE SALES_NO = '" + sArg_Sales_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            return dr;
        }

        public static SqlDataReader NEW_get_Sales_SOP(string sArg_Sales_No, string sArg_Ship_Type)
        {
            string sqlText = null;

            sqlText = "SELECT * FROM F_OM_SALES_SOP WHERE SALES_NO = '" + sArg_Sales_No + "'" +
                                                    " AND SHIP_TYPE = '" + sArg_Ship_Type + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            return dr;
        }

        public static string save_Sales_SOP(Form.frmSales_Input_SOP _FrmA, string sArg_Ship_Type)
        {
            string sqlText = null;

            sqlText = "INSERT INTO F_OM_SALES_SOP ( CUST_ID, CUST_NAME, SALES_NO, K_COMPANY_CODE, K_COMPANY_NAME, K_COMPANY_PIC_CODE, " +
                                                  " K_COMPANY_PIC_NAME, CNEE, M_CNEE_CODE, M_CNEE_NAME, MODE, POL_CODE, POL_NAME, " +
                                                  " POD_CODE, POD_NAME, LINER_CARR_COLOAD_CODE, LINER_CARR_COLOAD_NAME, INCOTERMS, " +
                                                  " VOL, WT, N_RATE, O_RATE, PROFIT, REQ1, REQ2, SHIP_TYPE, W_ID, W_DT ) " +
                                                  " VALUES ( " +
                                                  "'" + _FrmA.txt_Cust_Code.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.txt_Sales_No.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.pop_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.cbo_Mode.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.pop_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.cbo_Incoterms.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Vol.Text.Trim().Replace("'", "`").Replace(",","") + "'" + " , " +
                                                  "'" + _FrmA.txt_WT.Text.Trim().Replace("'", "`").Replace(",", "") + "'" + " , " +
                                                  "'" + _FrmA.txt_N_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_O_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Profit_Share.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Request_Item_1.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Request_Item_2.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + sArg_Ship_Type + "'" + " , " +
                                                  "'" + Common.comVarUserID + "'" + " , " +
                                                  "'" + Common.comVarUserDate + "'" +
                                                  " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Other_Sales_SOP(Form.frmSales_Input_SOP _FrmA, string sArg_Sales_No, string sArg_Ship_Type)
        {
            string sqlText = null;

            sqlText = "INSERT INTO F_OM_SALES_SOP ( CUST_ID, CUST_NAME, SALES_NO, K_COMPANY_CODE, K_COMPANY_NAME, K_COMPANY_PIC_CODE, " +
                                                  " K_COMPANY_PIC_NAME, CNEE, M_CNEE_CODE, M_CNEE_NAME, MODE, POL_CODE, POL_NAME, " +
                                                  " POD_CODE, POD_NAME, LINER_CARR_COLOAD_CODE, LINER_CARR_COLOAD_NAME, INCOTERMS, " +
                                                  " VOL, WT, N_RATE, O_RATE, PROFIT, REQ1, REQ2, SHIP_TYPE ) " +
                                                  " VALUES ( " +
                                                  "'" + _FrmA.txt_Cust_Code.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                  "'" + sArg_Sales_No + "'" + " , " +
                                                  "'" + _FrmA.pop_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.cbo_Mode.Text.Trim() + "'" + " , " +
                                                  "'" + _FrmA.pop_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.pop_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.cbo_Incoterms.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Vol.Text.Trim().Replace("'", "`").Replace(",", "") + "'" + " , " +
                                                  "'" + _FrmA.txt_WT.Text.Trim().Replace("'", "`").Replace(",", "") + "'" + " , " +
                                                  "'" + _FrmA.txt_N_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_O_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Profit_Share.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Request_Item_1.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + _FrmA.txt_Request_Item_2.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                  "'" + sArg_Ship_Type + "'" + " , " +
                                                  "'" + Common.comVarUserID + "'" + " , " +
                                                  "'" + Common.comVarUserDate + "'" +
                                                  " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }


        public static string delete_Sales_SOP(string sArg_Sales_No)
        {
            //======
            string sqlText = null;

            sqlText = "DELETE FROM F_OM_SALES_SOP WHERE SALES_NO = '" + sArg_Sales_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string update_Sales_SOP(Form.frmSales_Input_SOP _FrmA, string sArg_Ship_Type)
        {
            //=====
            string sqlText = null;

            sqlText = "UPDATE F_OM_SALES_SOP SET " +
                                                 " K_COMPANY_CODE     = " + "'" + _FrmA.pop_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_NAME     = " + "'" + _FrmA.txt_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_PIC_CODE = '" + _FrmA.pop_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_PIC_NAME = '" + _FrmA.txt_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " CNEE               = '" + _FrmA.txt_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " M_CNEE_CODE = '" + _FrmA.pop_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " M_CNEE_NAME = '" + _FrmA.txt_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " MODE = '" + _FrmA.cbo_Mode.Text.Trim() + "'" + " , " +
                                                 " POL_CODE = '" + _FrmA.pop_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POL_NAME = '" + _FrmA.txt_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POD_CODE = '" + _FrmA.pop_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POD_NAME = '" + _FrmA.txt_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " LINER_CARR_COLOAD_CODE = '" + _FrmA.pop_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " LINER_CARR_COLOAD_NAME = '" + _FrmA.txt_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " INCOTERMS = '" + _FrmA.cbo_Incoterms.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " VOL = '" + _FrmA.txt_Vol.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " WT = '" + _FrmA.txt_WT.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " N_RATE = '" + _FrmA.txt_N_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " O_RATE = '" + _FrmA.txt_O_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " PROFIT = '" + _FrmA.txt_Profit_Share.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " REQ1 = '" + _FrmA.txt_Request_Item_1.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " REQ2 = '" + _FrmA.txt_Request_Item_2.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " SHIP_TYPE = '" + sArg_Ship_Type + "' " + " , " +
                                                 " W_ID = " + "'" + Common.comVarUserID + "'" + " , " +
                                                 " W_DT = " + "'" + Common.comVarUserDate + "'" +
                                                 " WHERE CUST_ID=" + "'" + _FrmA.txt_Cust_Code.Text.Trim() + "'" +
                                                 " AND SALES_NO=" + "'" + _FrmA.txt_Sales_No.Text.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Other_Sales_SOP(Form.frmSales_Input_SOP _FrmA, string sArg_Sales_No, string sArg_Ship_Type)
        {
            //=====
            string sqlText = null;

            sqlText = "UPDATE F_OM_SALES_SOP SET " +
                                                 " K_COMPANY_CODE     = " + "'" + _FrmA.pop_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_NAME     = " + "'" + _FrmA.txt_K_Company.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_PIC_CODE = '" + _FrmA.pop_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " K_COMPANY_PIC_NAME = '" + _FrmA.txt_K_Company_PIC.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " CNEE               = '" + _FrmA.txt_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " M_CNEE_CODE = '" + _FrmA.pop_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " M_CNEE_NAME = '" + _FrmA.txt_M_Cnee.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " MODE = '" + _FrmA.cbo_Mode.Text.Trim() + "'" + " , " +
                                                 " POL_CODE = '" + _FrmA.pop_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POL_NAME = '" + _FrmA.txt_POL.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POD_CODE = '" + _FrmA.pop_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " POD_NAME = '" + _FrmA.txt_POD.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " LINER_CARR_COLOAD_CODE = '" + _FrmA.pop_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " LINER_CARR_COLOAD_NAME = '" + _FrmA.txt_Liner_Carr_Co.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " INCOTERMS = '" + _FrmA.cbo_Incoterms.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " VOL = '" + _FrmA.txt_Vol.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " WT = '" + _FrmA.txt_WT.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " N_RATE = '" + _FrmA.txt_N_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " O_RATE = '" + _FrmA.txt_O_Rate.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " PROFIT = '" + _FrmA.txt_Profit_Share.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " REQ1 = '" + _FrmA.txt_Request_Item_1.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " REQ2 = '" + _FrmA.txt_Request_Item_2.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                 " SHIP_TYPE = '" + sArg_Ship_Type + "' " + " , " +
                                                 " W_ID = " + "'" + Common.comVarUserID + "'" + " , " +
                                                 " W_DT = " + "'" + Common.comVarUserDate + "'" +
                                                 " WHERE CUST_ID=" + "'" + _FrmA.txt_Cust_Code.Text.Trim().Replace("'", "`") + "'" +
                                                 " AND SALES_NO=" + "'" + sArg_Sales_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string check_Data(string sArg_Sales_No)
        {
            //=====
            string sqlText = null;
            string chkData = null;

            //=====
            sqlText = "SELECT * FROM F_OM_SALES_SOP WHERE SALES_NO = '" + sArg_Sales_No + "'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            //=====
            if (dr.HasRows) chkData = "Y";
            else chkData = "N";
            dr.Close();

            return chkData;
        }

        public static string check_Data_2(string sArg_Sales_No, string sArg_DBO_Set)
        {
            //=====
            string sqlText = null;
            string chkData = null;

            //=====
            sqlText = "SELECT * FROM " + sArg_DBO_Set + "F_OM_SALES_SOP WHERE SALES_NO = '" + sArg_Sales_No + "'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            //=====
            if (dr.HasRows) chkData = "Y";
            else chkData = "N";
            dr.Close();

            return chkData;
        }


        public static string PushADD(string sMsg)
        {
            string sqlText = null;
            string[] msgSplit;

            msgSplit = sMsg.Split(':');

            sqlText = "INSERT INTO f_push ( sClientID, sType, sCode, sPush, note, f_id, w_dt) " +
                                                  " VALUES ( " +
                                                  "'" + msgSplit[1].Trim() + "'" + " , " +
                                                  "'" + msgSplit[2].Trim() + "'" + " , " +
                                                  "'" + msgSplit[3].Trim() + "'" + " , " +
                                                  "'0'" + " , " +
                                                  "''" + " , "  +
                                                  "''" + " , "  +
                                                  "CONVERT(VARCHAR, GETDATE(), 120) " +
                                                  " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }
    }
}
