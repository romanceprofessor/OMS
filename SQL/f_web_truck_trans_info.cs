using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    public class f_web_truck_trans_info
    {
        public static SqlDataReader get_Truck_Trans(string sArg_B_Ref_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_WEB_TRUCK_TRANS_INFO WHERE B_REF_NO = '" + sArg_B_Ref_No + "' ";          
            sqlText = sqlText + " ORDER BY SEQ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


         public static string save_Truck_EDI_Trans(string sArg_B_Ref_No, string sArg_Cargo_Type)
        {
            //=====
            string sqlText = null;
          

            //=====
            sqlText = "INSERT INTO F_WEB_TRUCK_TRANS_INFO ( B_REF_NO, SEQ, CARGO_TYPE, W_ID, W_DT) VALUES ( " +
                            "'" + sArg_B_Ref_No + "'" + " , " +
                            "'01'" + " , " +
                            "'" + sArg_Cargo_Type + "'" + " , " +
                            "'" + Common.comVarUserID + "'" + " , " +
                            "'" + Common.comVarUserDate + "'" + "  " +                              
                            " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
    }

    }
}
