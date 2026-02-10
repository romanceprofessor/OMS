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
    class f_om_booking_frt
    {
        public static SqlDataReader get_Booking_frt(string sArg_Booking_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_FRT WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY FRT_SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_Booking_frt(string sArg_Booking_No, string sArg_FRT_Code)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_FRT WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " AND " + "FRT_CODE = " + "'" + sArg_FRT_Code + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }


        public static string save_Booking_frt(string sArg_Booking_No, string sArg_FRT_Code, string sArg_FRT_Name, string sArg_Seq, string sArg_B_Currency, string sArg_Buying, string sArg_S_Currency,
                                              string sArg_Selling,    string sArg_Unit)
        {
            //=====
            string sqlText;
            string sBuying;
            string sSelling;

            //=====
            sBuying = sArg_Buying.Replace(",", "");
            sSelling = sArg_Selling.Replace(",", "");

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING_FRT ( B_REF_NO, FRT_CODE, FRT_NAME, FRT_SEQ, B_CURRENCY, BUYING, S_CURRENCY, SELLING, UNIT " +
                                " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_FRT_Code + "'" + " , " +
                        "'" + sArg_FRT_Name + "'" + " , " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_B_Currency + "'" + " , " +
                        "'" + sBuying + "'" + " , " +
                        "'" + sArg_S_Currency + "'" + " , " +
                        "'" + sSelling + "'" + " , " +
                        "'" + sArg_Unit + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Booking_frt(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING_FRT WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
