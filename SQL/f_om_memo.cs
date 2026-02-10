using F_LOGIS_CODE.CommonA;
using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OMS.SQL
{
    public class f_om_memo
    {
        public static SqlDataReader get_Memo_Data()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_MEMO WHERE USER_ID = '" + Common.comVarUserID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
   
        public static string Insert_Memo(string sArg_Location_X, string sArg_Location_Y, string sArg_Size_W, string sArg_Size_H, string sArg_Memo_Data)
        {
            //=====
            string sqlText = null;
            //=====   
            sqlText = "INSERT INTO F_OM_MEMO ( LOCATION_X, LOCATION_Y, SIZE_W, SIZE_H, MEMO, USER_ID) VALUES ( " +
                        "'" + sArg_Location_X + "'" + " , " +
                        "'" + sArg_Location_Y + "'" + " , " +
                        "'" + sArg_Size_W + "'" + " , " +
                        "'" + sArg_Size_H + "'" + " , " +
                        "'" + sArg_Memo_Data + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + "  " +
                        
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "SAVE";

        }

        public static string Update_Memo(string sArg_Location_X, string sArg_Location_Y, string sArg_Size_W, string sArg_Size_H, string sArg_Memo_Data)
        {
            //=====
            string sqlText = null;
            //=====   
            sqlText = "UPDATE F_OM_MEMO SET " +
                                 " LOCATION_X = " + "'" + sArg_Location_X + "'" + " , " +
                                 " LOCATION_Y = " + "'" + sArg_Location_Y + "'" + " , " +
                                 " SIZE_W = " + "'" + sArg_Size_W + "'" + " , " +
                                 " SIZE_H = " + "'" + sArg_Size_H + "'" + " , " +
                                 " MEMO = " + "'" + sArg_Memo_Data + "'" + "  " +
                                 " WHERE USER_ID = " + "'" + Common.comVarUserID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }
    }
}
