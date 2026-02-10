using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_misu_chui
    {
        public static SqlDataReader get_MISU_Chui(string sArg_Date_1, string sArg_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_MISU_CHUI WHERE MISU_DATE >= " + "'" + sArg_Date_1 + "'" + " AND " + "MISU_DATE <= " + "'" + sArg_Date_2 + "'" + " ORDER BY MISU_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
