using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_lq_dev_status
    {

        public static SqlDataReader get_Liquidation_Status()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_LQ_DEV_STATUS ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Liquidation_Status(string sArg_Sales_Man)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_LQ_DEV_STATUS WHERE SALES_MAN = " + "'" + sArg_Sales_Man + "'" + " ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Liquidation_Status_Customer_Name(string sArg_Customer_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_LQ_DEV_STATUS WHERE CUST_NAME = " + "'" + sArg_Customer_Name + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Liquidation_Status(string sArg_Seq, string sArg_Cust_Name, string sArg_DB, string sArg_I_Erp, string sArg_I_Cus, string sArg_I_Bom, string sArg_i_Wh, 
            string sArg_P_Ins, string sArg_P_Lgc, string sArg_P_Com, string sArg_Money_Status, string sArg_Remark, string sArg_Maintenance_Price, string sArg_Maintenance_Memo, string sArg_Pic_Name, string sArg_Pic_Email, string sArg_Pic_Tel)
        {
            string sqlText;
            //=====
            sqlText = "INSERT INTO F_LQ_DEV_STATUS ( SEQ, CUST_NAME, DB, I_ERP, I_CUS, I_BOM, I_WH, P_INS, P_LGC, P_COM, MONEY_STATUS, REMARK, MAINTENANCE_PRICE, MAINTENANCE_MEMO, PIC_NAME, PIC_EMAIL, PIC_TEL " +
                                " ) VALUES ( " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_Cust_Name + "'" + " , " +
                        "'" + sArg_DB + "'" + " , " +                     
                        "'" + sArg_I_Erp + "'" + " , " +
                        "'" + sArg_I_Cus + "'" + " , " +
                        "'" + sArg_I_Bom + "'" + " , " +
                        "'" + sArg_i_Wh + "'" + " , " +
                        "'" + sArg_P_Ins + "'" + " , " +
                        "'" + sArg_P_Lgc + "'" + " , " +
                        "'" + sArg_P_Com + "'" + " , " +                        
                        "'" + sArg_Money_Status + "'" + ",   " +
                        "'" + sArg_Remark + "'" + ",  " +

                        "'" + sArg_Maintenance_Price + "'" + ",  " +
                        "'" + sArg_Maintenance_Memo + "'" + ",  " +
                        "'" + sArg_Pic_Name + "'" + ",  " +
                        "'" + sArg_Pic_Email + "'" + ",  " +
                        "'" + sArg_Pic_Tel + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string update_Liquidation_Status(string sArg_Cust_Name, string sArg_Curr, string sArg_Payment, string sArg_Deposit, string sArg_Receivable, string sArg_Money_Status)
        {
            //=====
            string sqlText = null;

            //=====   
            sqlText = "UPDATE F_LQ_DEV_STATUS SET CURR    = " + "'" + sArg_Curr + "'" + ",   " +
                                          " PAYMENT       = " + "'" + sArg_Payment + "'" + ",   " +
                                          " DEPOSIT       = " + "'" + sArg_Deposit + "'" + ",   " +
                                          " RECEIVABLE    = " + "'" + sArg_Receivable + "'" + ",   " +
                                          " MONEY_STATUS  = " + "'" + sArg_Money_Status + "'" + "    " +
                                          " WHERE " +
                                          " CUST_NAME   = " + "'" + sArg_Cust_Name + "'";
                                        

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }
       
        public static string delete_Liquidation_Status()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_LQ_DEV_STATUS ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

    }
}
