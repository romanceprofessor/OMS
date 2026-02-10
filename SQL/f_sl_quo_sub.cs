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
    public class f_sl_quo_sub
    {
        public static DataTable get_Quo_Sub(string sArg_Quo_No, string sArg_Gubun)
        {
            //=====
            string sqlText = "";
            DataTable dt = new DataTable();


            sqlText = "SELECT * FROM F_SL_QUO_SUB WHERE QUO_NO = " + "'" + sArg_Quo_No.Trim() + "'" + " AND " +
                                                     "  GUBUN = " + "'" + sArg_Gubun.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static string save_Quo_Sub(string sArg_Quo_No,   string sArg_Gubun,     string sArg_SEQ,      string sArg_Frt_Code, 
                                          string sArg_Frt_Name, string sArg_Gubun_FLO, string sArg_Gubun_PC, string sArg_Curr,     
                                          string sSArg_Rate,    string sArg_Exc_Rate,
                                          string sArg_Qty,      string sArg_Unit,      string sArg_Amount,   string sArg_Cust_ID, 
                                          string sArg_Cust_Name,string sArg_Remark  )
        {
            //=====
            string sqlText = "";

            sqlText = "INSERT INTO F_SL_QUO_SUB ( " +
                                                  " QUO_NO,    GUBUN,     SEQ,       FRT_CODE,    FRT_NAME,   GUBUN_FLO, " +
                                                  " GUBUN_PC,  CURR,      RATE,      EXC_RATE,    QTY,        UNIT,      " + 
                                                  " AMOUNT,    CUST_ID,   CUST_NAME, REMARK                              " +
                                               " ) " +

                                               " VALUES ( " +

                                               "'" + sArg_Quo_No.Trim() + "'" + " , " +
                                               "'" + sArg_Gubun.Trim() + "'" + " , " +
                                               "'" + sArg_SEQ.Trim() + "'" + " , " +
                                               "'" + sArg_Frt_Code.Trim() + "'" + " , " +
                                               "'" + sArg_Frt_Name.Trim() + "'" + " , " +
                                               "'" + sArg_Gubun_FLO.Trim() + "'" + " , " +

                                               "'" + sArg_Gubun_PC.Trim() + "'" + " , " +
                                               "'" + sArg_Curr.Trim() + "'" + " , " +
                                               "'" + sSArg_Rate.Trim() + "'" + " , " +
                                               "'" + sArg_Exc_Rate.Trim().Replace(",", "") + "'" + " , " +
                                               
                                               "'" + sArg_Qty.Trim().Replace(",", "") + "'" + " , " +
                                               "'" + sArg_Unit.Trim() + "'" + " , " +
                                               "'" + sArg_Amount.Trim().Replace(",", "") + "'" + " , " +
                                               
                                               "'" + sArg_Cust_ID.Trim() + "'" + " , " +
                                               "'" + sArg_Cust_Name.Trim() + "'" + " , " +
                                               "'" + sArg_Remark.Trim().Replace("'", "`") + "'" + "  " +

                                               " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Quo_Sub(string sArg_Quotation_No)
        {
            //=====
            string sqlText = "";

            sqlText = "DELETE F_SL_QUO_SUB WHERE QUO_NO = " + "'" + sArg_Quotation_No.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

    }
}
