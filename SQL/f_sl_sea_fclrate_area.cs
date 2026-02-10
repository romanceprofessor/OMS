using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_sl_sea_fclrate_area
    {
        public static SqlDataReader get_SEA_FCL_Rate(string sArg_Area_ID)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_SEA_FCLRATE_AREA WHERE = '" + sArg_Area_ID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

    }
}
