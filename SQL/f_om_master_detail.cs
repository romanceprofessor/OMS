using F_LOGIS_CODE.CommonA;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OMS.SQL
{
    public class f_om_master_detail
    {
        public static DataTable get_Master_Detail(string sArg_Booking_No)
        {
            //=====
            DataTable dt_Booking = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_MASTER_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "' ORDER BY SEQ ASC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking.Clear();
            dt_Booking.Load(dr);

            return dt_Booking;

        }
        public static string save_MBL_No(string sArg_B_Ref_No, string sArg_Seq, string sArg_MBL_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_MASTER_DETAIL ( B_REF_NO, SEQ, MBL_NO ) VALUES ( " +
                        "'" + sArg_B_Ref_No + "'" + " , " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_MBL_No + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }


        public static string delete_MBL_No(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_MASTER_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

    }
}
