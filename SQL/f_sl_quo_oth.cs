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
    class f_sl_quo_oth
    {
        public static SqlDataReader get_Quo_OTH(string sArg_Quo_No, string sArg_Quo_Gubun)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUO_OTH WHERE QUO_NO = '" + sArg_Quo_No + "'" + " AND " + " QUO_GUBUN = " + "'" + sArg_Quo_Gubun.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo_OTH(string sArg_Quo_No,   string sArg_Quo_Gubun, string sArg_Seq,        string sArg_Frt_Disp_Name, string sArg_Cntr_Type,
                                          string sArg_O_Rate,   string sArg_S_Rate,    string sArg_S_Quantity, string sArg_S_UNIT,
                                          string sArg_S_Amount, string sArg_S_Vat)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_QUO_OTH ( " +
                                                            " QUO_NO, QUO_GUBUN, SEQ, FRT_DISP_NAME, CNTR_TYPE, " +
                                                            " O_RATE, S_RATE, S_QUANTITY, S_UNIT, S_AMOUNT, S_VAT " +
                                                            " ) VALUES ( " +
                                                            "'" + sArg_Quo_No + "'" + " , " +
                                                            "'" + sArg_Quo_Gubun + "'" + " , " +
                                                            "'" + sArg_Seq + "'" + " , " +
                                                            "'" + sArg_Frt_Disp_Name + "'" + " , " +
                                                            "'" + sArg_Cntr_Type + "'" + " , " +
                                                            "'" + sArg_O_Rate + "'" + " , " +
                                                            "'" + sArg_S_Rate + "'" + " , " +
                                                            "'" + sArg_S_Quantity + "'" + " , " +
                                                            "'" + sArg_S_UNIT + "'" + " , " +
                                                            "'" + sArg_S_Amount + "'" + " , " +
                                                            "'" + sArg_S_Vat + "'" +
                                                            " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Quo_OTH(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "DELETE FROM F_SL_QUO_OTH WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

    }
}
