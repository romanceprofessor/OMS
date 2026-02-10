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
    class f_om_booking_cntr
    {
        public static SqlDataReader get_Booking_cntr(string sArg_Booking_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_CNTR WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY CNTR_NO ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static string save_Booking_cntr(string sArg_Booking_No, string sArg_CNTR_No, string sArg_Seal_No, string sArg_T_W)
        {
            //=====
            string sqlText;
       
            //=====
            sqlText = "INSERT INTO F_OM_BOOKING_CNTR ( B_REF_NO, CNTR_NO, SEAL_NO, T_W " +
                                " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_CNTR_No + "'" + " , " +
                        "'" + sArg_Seal_No + "'" + " , " +
                        "'" + sArg_T_W + "'" + "  " +                       
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Booking_cntr(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING_CNTR WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
