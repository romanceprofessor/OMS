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
    public class f_sl_quotation_dom_oth
    {
        public static SqlDataReader get_Quo_Dom_OT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_QUOTATION_DOM_OTH WHERE QUO_NO = '" + sArg_Quo_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Quo_Dom_OT(string sArg_Quo_No, string sArg_Seq,  string sArg_Frt_Code, string sArg_Frt_Name, string sArg_Frt_Disp_Name,
                                             string sArg_20ft,   string sArg_40ft, string sArg_40hc,     string sArg_Remark)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_QUOTATION_DOM_OTH ( " +
                                                            " QUO_NO, SEQ, FRT_CODE, FRT_NAME, FRT_DISP_NAME, " +
                                                            " C_20FT, C_40FT, C_40HC, REMARK " +
                                                            " ) VALUES ( " +
                                                            "'" + sArg_Quo_No + "'" + " , " +
                                                            "'" + sArg_Seq + "'" + " , " +
                                                            "'" + sArg_Frt_Code + "'" + " , " +
                                                            "'" + sArg_Frt_Name + "'" + " , " +
                                                            "'" + sArg_Frt_Disp_Name + "'" + " , " +
                                                            "'" + sArg_20ft + "'" + " , " +
                                                            "'" + sArg_40ft + "'" + " , " +
                                                            "'" + sArg_40hc + "'" + " , " +
                                                            "'" + sArg_Remark + "'" +
                                                            " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Quo_Dom_OT(string sArg_Quo_No)
        {
            //=====
            string sqlText = null;

            sqlText = "DELETE FROM F_SL_QUOTATION_DOM_OTH WHERE QUO_NO = " + "'" + sArg_Quo_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }


    }
}
