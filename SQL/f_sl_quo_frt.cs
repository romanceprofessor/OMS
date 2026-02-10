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
    public class f_sl_quo_frt
    {
        public static SqlDataReader get_Quo_FRT()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUO_FRT";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Quo_FRT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUO_FRT WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo_FRT(string sArg_Quo_No,     string sArg_Seq,        string sArg_POL_Code,    string sArg_POL_Name, 
                                          string sArg_POD_Code,   string sArg_POD_Name,   string sArg_Liner_Code,  string sArg_Liner_Name,  
                                          string sArg_Cntr_Type,  string sArg_O_Rate,     string sArg_S_Rate,      string sArg_S_Quantity,
                                          string sArg_S_Unit,     string sArg_S_Amount )                                   
        {
            //=====
            string sqlText = null;


            sqlText = "INSERT INTO F_SL_QUO_FRT ( " +
                                                        " QUO_NO,    SEQ,         POL_CODE,    POL_NAME,  POD_CODE, " +
                                                        " POD_NAME,  LINER_CODE,  LINER_NAME,  CNTR_TYPE, O_RATE, " +  
                                                        " S_RATE,    S_QUANTITY,  S_UNIT,      S_AMOUNT " +
                                                        " ) VALUES ( " +

                                                        "'" + sArg_Quo_No + "'" + " , " +
                                                        "'" + sArg_Seq + "'" + " , " +
                                                        "'" + sArg_POL_Code + "'" + " , " +
                                                        "'" + sArg_POL_Name + "'" + " , " +
                                                        "'" + sArg_POD_Code + "'" + " , " +

                                                        "'" + sArg_POD_Name + "'" + " , " +
                                                        "'" + sArg_Liner_Code + "'" + " , " +
                                                        "'" + sArg_Liner_Name + "'" + " , " +
                                                        "'" + sArg_Cntr_Type + "'" + " , " +
                                                        "'" + sArg_O_Rate + "'" + " , " +

                                                        "'" + sArg_S_Rate + "'" + " , " +
                                                        "'" + sArg_S_Quantity + "'" + " , " +
                                                        "'" + sArg_S_Unit + "'" + " , " +
                                                        "'" + sArg_S_Amount + "'" +
                                                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Quo_FRT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "DELETE FROM F_SL_QUO_FRT WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
