using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_om_basic_freight
    {
        public static SqlDataReader get_Basic_Freight(string sArg_Ship_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BASIC_FREIGHT WHERE SHIP_TYPE = " + "'" + sArg_Ship_Type + "'" + " ORDER BY FRT_SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            
            return dr;
        }

        public static SqlDataReader get_Basic_Freight(string sArg_Ship_Type, string sArg_FRT_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_BASIC_FREIGHT WHERE SHIP_TYPE = " + "'" + sArg_Ship_Type + "'" + " AND " + "FRT_NAME = " + "'" + sArg_FRT_Name + "'"; 

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
