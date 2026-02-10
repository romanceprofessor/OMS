using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_booking_dimension
    {
        public static SqlDataReader get_Dimension(string sArg_Booking_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING_DIMENSION WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " ORDER BY D_SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static string save_Dimension(string sArg_Booking_No, string sArg_Seq, string sArg_Unit, string sArg_Horizontal, string sArg_Vertical, 
                                            string sArg_High,       string sArg_GW,  string sArg_QTY, string sArg_CBM,  string sArg_VWT,        string sArg_GWT)
        {
            //=====
            string sqlText;
            string sHorizontal;
            string sVertical;
            string sHigh;
            string sGW;
            string sQTY;
            string sCBM;
            string sVWT;
            string sGWT;

            //=====
            sHorizontal = sArg_Horizontal.Replace(",", "");
            sVertical = sArg_Vertical.Replace(",", "");
            sHigh = sArg_High.Replace(",", "");
            sGW = sArg_GW.Replace(",", "");
            sQTY = sArg_QTY.Replace(",", "");
            sCBM = sArg_CBM.Replace(",", "");
            sVWT = sArg_VWT.Replace(",", "");
            sGWT = sArg_GWT.Replace(",", "");

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING_DIMENSION ( B_REF_NO, D_SEQ, UNIT, HORIZONTAL, VERTICAL, HIGH, GW, QTY, CBM, VWT, GWT " +
                                " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_Unit + "'" + " , " +
                        "'" + sHorizontal + "'" + " , " +
                        "'" + sVertical + "'" + " , " +
                        "'" + sHigh + "'" + " , " +
                        "'" + sGW + "'" + " , " +
                        "'" + sQTY + "'" + " , " +
                        "'" + sCBM + "'" + " , " +
                        "'" + sVWT + "'" + " , " +
                        "'" + sGWT + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string delete_Dimension(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING_DIMENSION WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
