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
    public class f_om_booking_copy_check
    {
        public static SqlDataReader get_Booking_Copy_Check()
        {
            //=====
            string sqlText = "";

            sqlText = "SELECT * FROM F_OM_BOOKING_COPY_CHECK";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_Booking_Copy_Check(string sArg_Cust_ID)
        {
            //=====
            string sqlText = "";

            sqlText = "SELECT * FROM F_OM_BOOKING_COPY_CHECK WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader NEW_get_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Ship_Type)
        {
            //=====
            string sqlText = "";

            sqlText = "SELECT * FROM F_OM_BOOKING_COPY_CHECK_1 WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'" +
                                                           " AND SHIP_TYPE = " + "'" + sArg_Ship_Type.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Check_Copy)
        {
            //=====
            string sqlText = "";

            sqlText = "INSERT INTO F_OM_BOOKING_COPY_CHECK ( " +
                                                             " CUST_ID,     CHECK_COPY )" +
                                                  " VALUES ( " +
                                                             "'" + sArg_Cust_ID.Trim() + "'" + " , " +
                                                             "'" + sArg_Check_Copy.Trim() + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string NEW_save_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Ship_Type, string sArg_Check_Copy)
        {
            //=====
            string sqlText = "";

            sqlText = "INSERT INTO F_OM_BOOKING_COPY_CHECK_1 ( " +
                                                             " CUST_ID,     SHIP_TYPE,    CHECK_COPY )" +
                                                  " VALUES ( " +
                                                             "'" + sArg_Cust_ID.Trim() + "'" + " , " +
                                                             "'" + sArg_Ship_Type.Trim() + "'" + " , " +
                                                             "'" + sArg_Check_Copy.Trim() + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Check_Copy)
        {
            //=====
            string sqlText = "";

            sqlText = "UPDATE F_OM_BOOKING_COPY_CHECK SET " +
                                                          " CHECK_COPY = " + "'" + sArg_Check_Copy.Trim() + "'" +
                                                    " WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string NEW_update_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Check_Copy, string sArg_Ship_Type)
        {
            //=====
            string sqlText = "";

            sqlText = "UPDATE F_OM_BOOKING_COPY_CHECK_1 SET " +
                                                          " CHECK_COPY = " + "'" + sArg_Check_Copy.Trim() + "'" +
                                                    " WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'" +
                                                    " AND SHIP_TYPE = " + "'" + sArg_Ship_Type.Trim() + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static bool exist_Booking_Copy_Check(string sArg_Cust_ID)
        {
            //=====
            string sqlText = "";
            bool bChk = false;

            sqlText = "SELECT CUST_ID FROM F_OM_BOOKING_COPY_CHECK WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows) bChk = true;

            return bChk;
        }

        public static bool NEW_exist_Booking_Copy_Check(string sArg_Cust_ID, string sArg_Ship_Type)
        {
            //=====
            string sqlText = "";
            bool bChk = false;

            sqlText = "SELECT CUST_ID FROM F_OM_BOOKING_COPY_CHECK_1 WHERE CUST_ID = " + "'" + sArg_Cust_ID.Trim() + "'" +
                                                                 " AND SHIP_TYPE = " + "'" + sArg_Ship_Type.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows) bChk = true;

            return bChk;
        }

    }
}
