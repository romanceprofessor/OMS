
using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_booking_fr
    {
        //=====
        public static DataTable get_Booking_fr(string sArg_Booking_No)
        {
            //=====
            DataTable dt_Booking_Fr = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_FR WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY FRT_CODE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking_Fr.Clear();
            dt_Booking_Fr.Load(dr);

            return dt_Booking_Fr;

        }

        public static string save_Booking_fr(string sArg_Booking_No, string sArg_FRT_Code, string sArg_FRT_DESC, string sArg_DC, string sArg_CURR, string sArg_CWT,
                                             string sArg_Rate, string sArg_Charge, string sArg_CUST_ID, string sArg_CUST_NAME)
        {
            //=====
            string sqlText = null;

            //=====
            string sCWT = null;
            string sRate = null;
            string sCharge = null;

            sCWT = sArg_CWT.Replace(",", "");
            sRate = sArg_Rate.Replace(",", "");
            sCharge = sArg_Charge.Replace(",", "");

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING_FR ( B_REF_NO, FRT_CODE, FRT_NAME, DC, CURRENCY, CWT, RATE, CHARGE, CUST_ID, CUST_NAME, " +
                                                   " W_ID,     W_DT " +
                                " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_FRT_Code + "'" + " , " +
                        "'" + sArg_FRT_DESC + "'" + " , " +
                        "'" + sArg_DC + "'" + " , " +
                        "'" + sArg_CURR + "'" + " , " +
                        "'" + sCWT + "'" + " , " +
                        "'" + sRate + "'" + " , " +
                        "'" + sCharge + "'" + " , " +
                        "'" + sArg_CUST_ID + "'" + " , " +
                        "'" + sArg_CUST_NAME + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Booking_fr(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING_FR WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
