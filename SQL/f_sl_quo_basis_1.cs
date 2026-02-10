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
    public class f_sl_quo_basis_1
    {
        public static DataTable get_Basis_Rate(string sArg_Ship_Method, string sArg_FCL_LCL)
        {
            //=====
            DataTable dt = new DataTable();
            string sqlText = "";

            sqlText = "SELECT * FROM F_SL_QUO_BASIS_1 WHERE SHIP_METHOD IN ( " + sArg_Ship_Method.Trim() + " ) " + " AND FCL_LCL IN ( " + sArg_FCL_LCL.Trim() + " ) " +
                                                    " ORDER BY SEQ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }


    }
}
