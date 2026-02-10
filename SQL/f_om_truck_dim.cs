using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    class f_om_truck_dim
    {
        public static SqlDataReader get_Truck_DIM(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_DIM WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY D_SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Truck_DIM_Summary(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT SUM(CONVERT(INT, QTY)) AS QTY, SUM(CONVERT(INT, WT)) AS WT, SUM(CONVERT(INT, SIZE)) AS SIZE FROM F_OM_TRUCK_DIM WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " GROUP BY QTY, WT, SIZE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Truck_DIM(string sArg_Booking_No, string sArg_Seq, string sArg_Unit, string sArg_Horizontal, string sArg_Vertical, string sArg_Height, 
                                            string sArg_QTY, string sArg_WT, string sArg_Size, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;
            
            //=====
            sqlText = "INSERT INTO F_OM_TRUCK_DIM ( B_REF_NO, D_SEQ, UNIT, HORIZONTAL, VERTICAL, HEIGHT, QTY, WT, SIZE, FLOGIS_TRUCK_CODE " +
                            " ) VALUES ( " +
                            "'" + sArg_Booking_No + "'" + " , " +
                            "'" + sArg_Seq + "'" + " , " +
                            "'" + sArg_Unit + "'" + " , " +
                            "'" + sArg_Horizontal + "'" + " , " +
                            "'" + sArg_Vertical + "'" + " , " +
                            "'" + sArg_Height + "'" + " , " +
                            "'" + sArg_QTY + "'" + " , " +
                            "'" + sArg_WT + "'" + " , " +
                            "'" + sArg_Size + "'" + ",   " +
                            "'" + sArg_Truck_Code + "'" + "   " +
                            " ) ";
           
            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Truck_DIM(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_TRUCK_DIM WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
