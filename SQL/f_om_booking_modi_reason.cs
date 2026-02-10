using System;

using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_booking_modi_reason
    {
        //=====
        public static string get_Booking_Modi_Reason_Count(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;
            string sResult = null;

            //=====
            sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING_M_REASON WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            dr.Read();
            sResult = dr[0].ToString();
            dr.Close();

            return sResult;
        }

        public static SqlDataReader get_Booking_Modi_Reason(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_M_REASON WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY SEQ DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Booking_Modi_Reason(string sArg_Booking_No, string sArg_Reason_Text)
        {
            //=====
            string sqlText = null;
            int iSeq_No;
            string sSeq_No = null;

            //=====
            sqlText = "SELECT MAX(SEQ) FROM F_OM_BOOKING_M_REASON WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                sSeq_No = dr[0].ToString();
                if (sSeq_No != "")
                {
                    iSeq_No = Convert.ToInt32(sSeq_No) + 1;
                    sSeq_No = iSeq_No.ToString("00");
                }
                else
                {
                    sSeq_No = "01";
                }
            }
            else
            {
                sSeq_No = "01";
            }
            dr.Close();

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING_M_REASON ( B_REF_NO, SEQ, M_REASON, W_ID, W_DT " +
                            " ) VALUES ( " +
                            "'" + sArg_Booking_No + "'" + " , " +
                            "'" + sSeq_No + "'" + " , " +
                            "'" + sArg_Reason_Text + "'" + " , " +
                            "'" + Common.comVarUserID + "'" + " , " +
                            "'" + Common.comVarUserDate + "'" + "   " +
                            " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_Booking_Modi_Reason(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING_M_REASON WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

    }
}
