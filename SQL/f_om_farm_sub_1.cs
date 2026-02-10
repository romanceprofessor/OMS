using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_farm_sub_1
    {
        //=====
        public static SqlDataReader get_Farm_Sub_1(string sArg_CustID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_SUB_1 WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " ORDER BY M_DATE DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Farm_Sub_1(string sArg_CustID, string sArg_Meet_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_SUB_1 WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " AND " +
                                                         " M_DATE  = " + "'" + sArg_Meet_Date + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //=====
        public static string save_Farm_Sub_1(string sArg_CustID, string sArg_Meet_Date, string sArg_Contents)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_FARM_SUB_1 ( CUST_ID, M_DATE, M_CONTENTS " +
                                " ) VALUES ( " +
                        "'" + sArg_CustID + "'" + " , " +
                        "'" + sArg_Meet_Date + "'" + " , " +
                        "'" + sArg_Contents + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Farm_Sub_1(string sArg_CustID, string sArg_Meet_Date, string sArg_Contents)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_FARM_SUB_1 SET M_CONTENTS = " + "'" + sArg_Contents + "'" + "   " +
                                                " WHERE " +
                                                " CUST_ID    = " + "'" + sArg_CustID + "'" + " AND " +
                                                " M_DATE     = " + "'" + sArg_Meet_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Farm_Sub_1(string sArg_CustID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_FARM_SUB_1 WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Farm_Sub_1(string sArg_CustID, string sArg_Meet_Date)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_FARM_SUB_1 WHERE CUST_ID = " + "'" + sArg_CustID + "'" + " AND " + " M_DATE  = " + "'" + sArg_Meet_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
