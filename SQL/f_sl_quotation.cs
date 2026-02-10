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
    public class f_sl_quotation
    {
        public static SqlDataReader get_Quo()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUOTATION";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Quo(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUOTATION WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo(string sArg_Quo_No, Form.frmRate_Quotation _frmA)
        {
            //=====
            string sqlText = null;
            string Exc_DT, Write_DT;
            string sStatus = "";

            //=====
            switch (_frmA.cbo_Status.Text.Trim())
            {
                case "FILING": sStatus = "F"; break;
                case "APPROVE": sStatus = "A"; break;
                case "PENDING": sStatus = "P"; break;
                case "REJECT": sStatus = "R"; break;
            }

            //=====
            Exc_DT = _frmA.dtm_Exc.Text.Trim().Replace("-", "").Replace("_", "");
            Write_DT = _frmA.dtm_Write.Text.Trim().Replace("-", "").Replace("_", "");


            sqlText = "INSERT INTO F_SL_QUOTATION ( QUO_NO,   CUST_ID,    CUST_NAME,    CUST_PIC_ID,   CUST_PIC_NAME, " +
                                                  " ITEM_ID,  ITEM_NAME,  STATUS,       SUBJECT,       EXC_DATE, " +
                                                  " CURR,     EXC_RATE,   FEEDBACK,     REMARK,        W_ID,    W_DT " +
                                                  ")" +
                                                  " VALUES ( " +
                                                  "'" + sArg_Quo_No.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_PIC.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_PIC_Name.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_Item_Code.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Item_Name.Text.Trim() + "'" + " , " +
                                                  "'" + sStatus + "'" + " , " +
                                                  "'" + _frmA.txt_Subject.Text.Trim() + "'" + " , " +
                                                  "'" + Exc_DT + "'" + " , " +
                                                  "'" + _frmA.txt_Curr.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Exc_Rate.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.mem_Feedback.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.mem_Remark.Text.Trim() + "'" + " , " +
                                                  "'" + Common.comVarUserID + "'" + " , " +
                                                  "'" + Write_DT + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Quo_2(Form.frmRate_Quotation_2 _frmA, string sArg_Quo_No)
        {
            //=====
            string sqlText = null;
            string Exc_DT, Write_DT;
            string sStatus = "";

            //=====
            switch (_frmA.cbo_Status.Text.Trim())
            {
                case "FILING": sStatus = "F"; break;
                case "APPROVE": sStatus = "A"; break;
                case "PENDING": sStatus = "P"; break;
                case "REJECT": sStatus = "R"; break;
            }

            //=====
            Exc_DT = _frmA.dtm_Exc_Date.Text.Trim().Replace("-", "").Replace("_", "");
            Write_DT = _frmA.dtm_Write.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            sqlText = "INSERT INTO F_SL_QUOTATION ( QUO_NO,   CUST_ID,    CUST_NAME,  CUST_PIC_ID,  CUST_PIC_NAME, " +
                                                  " ITEM_ID,  ITEM_NAME,  STATUS,     SUBJECT,      EXC_DATE,  " +
                                                  " CURR,     EXC_RATE,   FEEDBACK,   REMARK,       SALES_NO,  " +
                                                  " W_ID,      W_DT " +
                                                  " ) " +
                                                  " VALUES ( " +
                                                  "'" + sArg_Quo_No.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_PIC.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_PIC_Name.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.pop_Item_Code.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Item_Name.Text.Trim() + "'" + " , " +
                                                  "'" + sStatus + "'" + " , " +
                                                  "'" + _frmA.txt_Subject.Text.Trim() + "'" + " , " +
                                                  "'" + Exc_DT + "'" + " , " +
                                                  "'" + _frmA.txt_Curr.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Exc_Rate.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.mem_Feedback.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.mem_Remark.Text.Trim() + "'" + " , " +
                                                  "'" + _frmA.txt_Sales_No.Text.Trim() + "'" + " , " +
                                                  "'" + Common.comVarUserID + "'" + " , " +
                                                  "'" + Write_DT + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
            
        }

        public static string update_Quo(Form.frmRate_Quotation _frmA)
        {
            //=====
            string sqlText = "";
            string sExc_DT, Write_DT;
            string sStatus = "";

            //=====
            switch (_frmA.cbo_Status.Text.Trim())
            {
                case "FILING": sStatus = "F"; break;
                case "APPROVE": sStatus = "A"; break;
                case "PENDING": sStatus = "P"; break;
                case "REJECT": sStatus = "R"; break;
            }

            //=====
            sExc_DT = _frmA.dtm_Exc.Text.Trim().Replace("-", "").Replace("_", "");
            Write_DT = _frmA.dtm_Write.Text.Trim().Replace("-", "").Replace("_", "");

            sqlText = "UPDATE F_SL_QUOTATION SET " +
                                                 " CUST_ID = " + "'" + _frmA.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                 " CUST_NAME = " + "'" + _frmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                 " CUST_PIC_ID = " + "'" + _frmA.pop_PIC.Text.Trim() + "'" + " , " +
                                                 " CUST_PIC_NAME = " + "'" + _frmA.txt_PIC_Name.Text.Trim() + "'" + " , " +
                                                 " ITEM_ID = " + "'" + _frmA.pop_Item_Code.Text.Trim() + "'" + " , " +
                                                 " ITEM_NAME = " + "'" + _frmA.txt_Item_Name.Text.Trim() + "'" + " , " +
                                                 " STATUS = " + "'" + sStatus + "'" + " , " +
                                                 " SUBJECT = " + "'" + _frmA.txt_Subject.Text.Trim() + "'" + " , " +
                                                 " EXC_DATE = " + "'" + sExc_DT + "'" + " , " +
                                                 " CURR = " + "'" + _frmA.txt_Curr.Text.Trim() + "'" + " , " +
                                                 " EXC_RATE = " + "'" + _frmA.txt_Exc_Rate.Text.Trim() + "'" + " , " +
                                                 " FEEDBACK = " + "'" + _frmA.mem_Feedback.Text.Trim() + "'" + " , " +
                                                 " REMARK = " + "'" + _frmA.mem_Remark.Text.Trim() + "'" + " , " +
                                                 " W_ID = " + "'" + Common.comVarUserID + "'" + " , " +
                                                 " W_DT = " + "'" + Write_DT + "'" +
                                                 " WHERE " +
                                                 " QUO_NO = " + "'" + _frmA.txt_Quotation_No.Text.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Quo_2(Form.frmRate_Quotation_2 _frmA)
        {
            //=====
            string sqlText = "";
            string sExc_DT, Write_DT;
            string sStatus = "";

            //=====
            switch (_frmA.cbo_Status.Text.Trim())
            {
                case "FILING": sStatus = "F"; break;
                case "APPROVE": sStatus = "A"; break;
                case "PENDING": sStatus = "P"; break;
                case "REJECT": sStatus = "R"; break;
            }

            //=====
            sExc_DT = _frmA.dtm_Exc_Date.Text.Trim().Replace("-", "").Replace("_", "");
            Write_DT = _frmA.dtm_Write.Text.Trim().Replace("-", "").Replace("_", "");

            sqlText = "UPDATE F_SL_QUOTATION SET " +
                                                 " CUST_ID = " + "'" + _frmA.pop_Cust_ID.Text.Trim() + "'" + " , " +
                                                 " CUST_NAME = " + "'" + _frmA.txt_Cust_Name.Text.Trim() + "'" + " , " +
                                                 " CUST_PIC_ID = " + "'" + _frmA.pop_PIC.Text.Trim() + "'" + " , " +
                                                 " CUST_PIC_NAME = " + "'" + _frmA.txt_PIC_Name.Text.Trim() + "'" + " , " +
                                                 " ITEM_ID = " + "'" + _frmA.pop_Item_Code.Text.Trim() + "'" + " , " +
                                                 " ITEM_NAME = " + "'" + _frmA.txt_Item_Name.Text.Trim() + "'" + " , " +
                                                 " STATUS = " + "'" + sStatus + "'" + " , " +
                                                 " SUBJECT = " + "'" + _frmA.txt_Subject.Text.Trim() + "'" + " , " +
                                                 " EXC_DATE = " + "'" + sExc_DT + "'" + " , " +
                                                 " CURR = " + "'" + _frmA.txt_Curr.Text.Trim() + "'" + " , " +
                                                 " EXC_RATE = " + "'" + _frmA.txt_Exc_Rate.Text.Trim() + "'" + " , " +
                                                 " FEEDBACK = " + "'" + _frmA.mem_Feedback.Text.Trim() + "'" + " , " +
                                                 " REMARK = " + "'" + _frmA.mem_Remark.Text.Trim() + "'" + " , " +
                                                 " SALES_NO = " + "'" + _frmA.txt_Sales_No.Text.Trim() + "'" + " , " +
                                                 " W_ID = " + "'" + Common.comVarUserID + "'" + " , " +
                                                 " W_DT = " + "'" + Write_DT + "'" +
                                                 " WHERE " +
                                                 " QUO_NO = " + "'" + _frmA.txt_Quotation_No.Text.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }


        public static string delete_Quo(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "DELETE FROM F_SL_QUOTATION WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static bool check_Data(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;
            bool bChk = false;

            //=====
            sqlText = "SELECT * FROM F_SL_QUOTATION WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows) bChk = true;

            return bChk;
        }

    }
}
