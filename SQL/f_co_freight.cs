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
    class f_co_freight
    {
        //=====
        public static DataTable get_Freight(string sArg_Ship_Method, string sArg_Ship_Type)
        {
            //=====
            DataTable dt_Freight = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_CO_FREIGHT WHERE " +
                                        "SHIP_METHOD = " + "'" + sArg_Ship_Method + "'" + " AND " +
                                        "SHIP_TYPE     = " + "'" + sArg_Ship_Type + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Freight.Clear();
            dt_Freight.Load(dr);

            return dt_Freight;
        }

        public static DataTable get_Freight(string sArg_FRT_Code, string sArg_Ship_Method, string sArg_Ship_Type)
        {
            //=====
            DataTable dt_Freight = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_CO_FREIGHT WHERE " +
                                        "FRT_CODE      = " + "'" + sArg_FRT_Code + "'" + " AND " +
                                        "SHIP_METHOD = " + "'" + sArg_Ship_Method + "'" + " AND " +
                                        "SHIP_TYPE     = " + "'" + sArg_Ship_Type + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Freight.Clear();
            dt_Freight.Load(dr);

            return dt_Freight;

        }

    }
}
