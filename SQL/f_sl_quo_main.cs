using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;
using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_sl_quo_main
    {
        public static DataTable get_Quo_Main()
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();

            sqlText = "SELECT * FROM F_SL_QUO_MAIN ORDER BY QUO_NO";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static DataTable get_Quo_Main(string sArg_Quotation_No)
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();

            sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static SqlDataReader get_Quo_Main_SalesNo(string sArg_Sales_No)
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();

            sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE SALES_NO = " + "'" + sArg_Sales_No.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Quo_Main_DateTime(string sArg_Date1, string sArg_Date2, string sArg_Flag)
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();

            switch (sArg_Flag)
            {
                case "Y":
                    sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE W_DT >= '" + sArg_Date1 + "' AND " + " W_DT <= '" + sArg_Date2 + "'" +
                              " AND VALIDATE >= '" + Common.comVarUserDate + "'" + 
                              " ORDER BY W_DT DESC";
                    break;
                default:
                    sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE W_DT >= '" + sArg_Date1 + "' AND " + " W_DT <= '" + sArg_Date2 + "'" + " ORDER BY W_DT DESC";
                    break;
            }

            

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static DataTable get_Quo_Main_FM_PIC(string sArg_Date1, string sArg_Date2, string sArg_FM_PIC, string sArg_Flag)
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();

            switch (sArg_Flag)
            {
                case "Y":
                    sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE W_DT >= '" + sArg_Date1 + "' AND " + " W_DT <= '" + sArg_Date2 + "'" +
                                                                                   " AND " + " W_ID = " + "'" + sArg_FM_PIC + "'" +
                                                                                   " AND VALIDATE >= '" + Common.comVarUserDate + "'" + 
                                                                                             " ORDER BY W_DT DESC";
                    break;

                default:
                    sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE W_DT >= '" + sArg_Date1 + "' AND " + " W_DT <= '" + sArg_Date2 + "'" +
                                                                                   " AND " + " W_ID = " + "'" + sArg_FM_PIC + "'" +
                                                                                             " ORDER BY W_DT DESC";
                    break;
            }

            

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static string save_Quo_Main(Form.frmQuotation_Input _frm, string sArg_Quotation_No)
        {
            //=====
            string sqlText = "";
            string sShipMent_Method = "", sSales_Type = "", sCargo_Type = "";

            //===== Shipment Method ( Ocean Export : OE , Ocean Import : OI , Air Export : AE , Air Import : AI , Triangle : TT ,  NONE : NN )
            switch (_frm.cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export": sShipMent_Method = "OE"; break;
                case "Ocean Import": sShipMent_Method = "OI"; break;
                case "Air Export": sShipMent_Method = "AE"; break;
                case "Air Import": sShipMent_Method = "AI"; break;
                case "Triangle": sShipMent_Method = "TT"; break;
                case "NONE": sShipMent_Method = "NN"; break;
            }

            //===== Sales Type ( SALES : S , NOMI : O , FREE : F , LEAD : L , NONE : N )
            switch (_frm.cbo_Sales_Type.Text.Trim())
            {
                case "SALES": sSales_Type = "S"; break;
                case "NOMI": sSales_Type = "O"; break;
                case "FREE": sSales_Type = "F"; break;
                case "LEAD": sSales_Type = "L"; break;
                case "NONE": sSales_Type = "N"; break;
            }

            //===== Cargo Type ( FCL : F , LCL : L )
            switch (_frm.cbo_Cargo_Type.Text.Trim())
            {
                case "FCL": sCargo_Type = "F"; break;
                case "LCL": sCargo_Type = "L"; break;
            }


            sqlText = "INSERT INTO F_SL_QUO_MAIN ( " +
                                                   " QUO_NO,         SALES_NO,     CUST_ID,       CUST_NAME,       CUST_PIC_ID,     " +
                                                   " CUST_PIC_NAME,  POL_CODE,     POL_NAME,      POD_CODE,        POD_NAME,        " +
                                                   " SUBJECT,        SHIP_METHOD,  TERMS,         SALES_TYPE,      CARGO_TYPE,      " +
                                                   " CURR,           EXC_RATE,     REMARK,        VALIDATE,        W_ID,            " + 
                                                   " W_DT                                                                           " +

                                                " ) " +

                                                " VALUES ( " +
                                                           "'" + sArg_Quotation_No.Trim() + "'" + " , " +
                                                           "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                                                           
                                                           "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.txt_POL.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.txt_POD.Text.Trim() + "'" + " , " +

                                                           "'" + _frm.txt_Subject.Text.Trim() + "'" + " , " +
                                                           "'" + sShipMent_Method.Trim() + "'" + " , " +
                                                           "'" + _frm.cbo_Terms.Text.Trim() + "'" + " , " +
                                                           "'" + sSales_Type.Trim() + "'" + " , " +
                                                           "'" + sCargo_Type.Trim() + "'" + " , " +

                                                           "'" + _frm.cbo_Curr.Text.Trim() + "'" + " , " +
                                                           "'" + _frm.txt_Exc_Rate.Text.Trim().Replace(",", "") + "'" + " , " +
                                                           "'" + _frm.mem_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                                                           "'" + _frm.dtm_Validate.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                                                           "'" + Common.comVarUserID + "'" + " , " +
                                                           
                                                           "'" + Common.comVarUserDate + "'" + "  " +
                                                         " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);


            return "SAVE";
        }

        public static string update_Quo_Main(Form.frmQuotation_Input _frm)
        {
            //=====
            string sqlText = "";
            string sShipMent_Method = "", sSales_Type = "", sCargo_Type = "";

            //===== Shipment Method ( Ocean Export : OE , Ocean Import : OI , Air Export : AE , Air Import : AI , Triangle : TT ,  NONE : NN )
            switch (_frm.cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export": sShipMent_Method = "OE"; break;
                case "Ocean Import": sShipMent_Method = "OI"; break;
                case "Air Export": sShipMent_Method = "AE"; break;
                case "Air Import": sShipMent_Method = "AI"; break;
                case "Triangle": sShipMent_Method = "TT"; break;
                case "NONE": sShipMent_Method = "NN"; break;
            }

            //===== Sales Type ( SALES : S , NOMI : O , FREE : F , LEAD : L , NONE : N )
            switch (_frm.cbo_Sales_Type.Text.Trim())
            {
                case "SALES": sSales_Type = "S"; break;
                case "NOMI": sSales_Type = "O"; break;
                case "FREE": sSales_Type = "F"; break;
                case "LEAD": sSales_Type = "L"; break;
                case "NONE": sSales_Type = "N"; break;
            }

            //===== Cargo Type ( FCL : F , LCL : L )
            switch (_frm.cbo_Cargo_Type.Text.Trim())
            {
                case "FCL": sCargo_Type = "F"; break;
                case "LCL": sCargo_Type = "L"; break;
            }

            sqlText = "UPDATE F_SL_QUO_MAIN SET " +
                                                
                                                " SALES_NO = " + "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                                                " CUST_ID = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                " CUST_NAME = " + "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                " CUST_PIC_ID = " + "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                                                " CUST_PIC_NAME = " + "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +

                                                " POL_CODE = " + "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                                                " POL_NAME = " + "'" + _frm.txt_POL.Text.Trim() + "'" + " , " +

                                                " POD_CODE = " + "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                                                " POD_NAME = " + "'" + _frm.txt_POD.Text.Trim() + "'" + " , " +

                                                " SUBJECT = " + "'" + _frm.txt_Subject.Text.Trim() + "'" + " , " +
                                                
                                                " SHIP_METHOD = " + "'" + sShipMent_Method.Trim() + "'" + " , " +
                                                " TERMS = " + "'" + _frm.cbo_Terms.Text.Trim() + "'" + " , " +
                                                " SALES_TYPE = " + "'" + sSales_Type.Trim() + "'" + " , " +
                                                " CARGO_TYPE = " + "'" + sCargo_Type.Trim() + "'" + " , " +

                                                " CURR = " + "'" + _frm.cbo_Curr.Text.Trim() + "'" + " , " +
                                                " EXC_RATE = " + "'" + _frm.txt_Exc_Rate.Text.Trim().Replace(",", "") + "'" + " , " +

                                                " REMARK = " + "'" + _frm.mem_Remark.Text.Trim() + "'" + " , " +

                                                " VALIDATE = " + "'" + _frm.dtm_Validate.Text.Trim().Replace("-", "").Replace("_", "") + "'" + "  " +

                                                " WHERE QUO_NO = " + "'" + _frm.txt_Quotation_No.Text.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Quo_Main(string sArg_Quotation_No)
        {
            //=====
            string sqlText = "";

            sqlText = "DELETE FROM F_SL_QUO_MAIN WHERE QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }


        public static bool check_Quo_Main(string sArg_Quotation_No)
        {
            //=====
            string sqlText = "";
            bool bCheck_Data = false;

            sqlText = "SELECT * FROM F_SL_QUO_MAIN WHERE QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                bCheck_Data = true;
            }
            else
            {
                bCheck_Data = false;
            }

            return bCheck_Data;
        }
    }
}
