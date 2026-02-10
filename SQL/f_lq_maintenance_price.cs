using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_lq_maintenance_price
    {
        public static SqlDataReader get_Maintenance_Price(string Arg_Cust_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_LQ_MAINTENANCE_PRICE WHERE CUST_NAME = " + "'" + Arg_Cust_Name + "'" + " ORDER BY MAINTENANCE_MONTH ";
            
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Maintenance_Price(string Arg_Cust_Name, string Arg_Maintenance_Month)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_LQ_MAINTENANCE_PRICE WHERE ";
            sqlText = sqlText + " CUST_NAME = '" + Arg_Cust_Name + "' ";
            sqlText = sqlText + " AND MAINTENANCE_MONTH = '" + Arg_Maintenance_Month + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
