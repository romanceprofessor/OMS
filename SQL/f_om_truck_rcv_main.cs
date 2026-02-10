using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_truck_rcv_main
    {
        public static SqlDataReader get_Truck_RCV_Main(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_RCV_MAIN WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
