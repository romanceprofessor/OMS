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
    public class f_sl_quotation_frt
    {
        public static SqlDataReader get_Quo_FRT()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUOTATION_FRT";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Quo_FRT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUOTATION_FRT WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo_FRT(string sArg_Quo_No,     string sArg_Seq,    string sArg_POL_Code, string sArg_POL_Name, string sArg_POD_Code, string sArg_POD_Name,
                                          string sArg_Liner_Code, string sArg_O_20FT, string sArg_O_40FT,   string sArg_O_40HC,   string sArg_B_20FT,   string sArg_B_40FT,
                                          string sArg_B_40HC,     string sArg_S_20FT,     string sArg_S_40FT, string sArg_S_40_HC,  string sArg_REMARK)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_QUOTATION_FRT ( " +
                                                        " QUO_NO,    SEQ,         POL_CODE,  POL_NAME,  POD_CODE, " +
                                                        " POD_NAME,  LINER_CODE,  O_20FT,    O_40FT,    O_40HC, " +
                                                        " B_20FT,    B_40FT,      B_40HC,    S_20FT,    S_40FT," +
                                                        " S_40HC,    REMARK " +
                                                        " ) VALUES ( " +

                                                        "'" + sArg_Quo_No + "'" + " , " +
                                                        "'" + sArg_Seq + "'" + " , " +
                                                        "'" + sArg_POL_Code + "'" + " , " +
                                                        "'" + sArg_POL_Name + "'" + " , " +
                                                        "'" + sArg_POD_Code + "'" + " , " +

                                                        "'" + sArg_POD_Name + "'" + " , " +
                                                        "'" + sArg_Liner_Code + "'" + " , " +
                                                        "'" + sArg_O_20FT + "'" + " , " +
                                                        "'" + sArg_O_40FT + "'" + " , " +
                                                        "'" + sArg_O_40HC + "'" + " , " +

                                                        "'" + sArg_B_20FT + "'" + " , " +
                                                        "'" + sArg_B_40FT + "'" + " , " +
                                                        "'" + sArg_B_40HC + "'" + " , " +
                                                        "'" + sArg_S_20FT + "'" + " , " +
                                                        "'" + sArg_S_40FT + "'" + " , " +

                                                        "'" + sArg_S_40_HC + "'" + " , " +
                                                        "'" + sArg_REMARK + "'" +
                                                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Quo_FRT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "DELETE FROM F_SL_QUOTATION_FRT WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

    }
}
