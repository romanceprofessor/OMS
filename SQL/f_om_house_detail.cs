using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    public class f_om_house_detail
    {
        public static SqlDataReader get_HOUSE_Detail(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_HOUSE_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_HOUSE_Detail(string sArg_Booking_No, string sArg_SEQ, string sArg_HBL_No)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "INSERT INTO F_OM_HOUSE_DETAIL ( B_REF_NO, SEQ, HBL_NO ) VALUES ( " +
                      "'" + sArg_Booking_No + "'" + " , " +
                      "'" + sArg_SEQ + "'" + " , " +
                      "'" + sArg_HBL_No + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_HOUSE_Detail(string sArg_Booking_No, string sArg_HBL_No)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "DELETE FROM F_OM_HOUSE_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " AND HBL_NO = " + "'" + sArg_HBL_No.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
