using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_farm_sub_2
    {
        public static SqlDataReader get_Farm_Sub_2(string sArg_CustID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_SUB_2 WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Farm_Sub_2(string sArg_CustID, string sArg_M_Req)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_FARM_SUB_2 ( CUST_ID, M_REQ " +
                                " ) VALUES ( " +
                        "'" + sArg_CustID + "'" + " , " +
                        "'" + sArg_M_Req + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Farm_Sub_2(string sArg_CustID, string sArg_M_Req)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_FARM_SUB_2 SET M_REQ   = " + "'" + sArg_M_Req + "'" + "   " +
                                                " WHERE " +
                                                " CUST_ID = " + "'" + sArg_CustID + "'";
                                                
            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Farm_Sub_2(string sArg_CustID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_FARM_SUB_2 WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
