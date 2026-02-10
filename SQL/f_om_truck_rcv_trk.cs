using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_truck_rcv_trk
    {
        public static SqlDataReader get_Truck_RCV_TRK(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_RCV_TRK WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Truck_RCV_TRK(string sArg_Booking_No, string sArg_T_type, string sArg_Seq)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_RCV_TRK WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " AND " +
                                                            " T_TYPE   = " + "'" + sArg_T_type + "'" + " AND " +
                                                            " SEQ      = " + "'" + sArg_Seq + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
