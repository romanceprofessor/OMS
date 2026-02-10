using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_truck_edi_cancel
    {
        public static string save_Truck_EDI_Cancel(string sArg_Booking_No, string sCancel_Date, string sArg_Truck_Code)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_TRUCK_EDI_CANCEL (B_REF_NO, EDI_SEND_DT, FLOGIS_TRUCK_CODE, W_ID, W_DT" +
                                  " ) VALUES ( " +
                                  "'" + sArg_Booking_No + "'" + " , " +
                                  "'" + sCancel_Date + "'" + " , " +
                                  "'" + sArg_Truck_Code + "'" + " , " +
                                  "'" + Common.comVarUserID + "'" + " , " +
                                  "'" + Common.comVarUserDate + "'" + "   " +
                                  " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }
    }
}
