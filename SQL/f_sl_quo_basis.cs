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
    public class f_sl_quo_basis
    {
        public static SqlDataReader get_Quo_Basis(string sArg_Quo_Gubun)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT DISTINCT(FRT_DISP_NAME) FROM F_SL_QUO_BASIS WHERE QUO_GUBUN = " + "'" + sArg_Quo_Gubun.Trim() + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Quo_Basis_1(string sArg_Flag, string sArg_Quo_Gubun, string sArg_FRT_Disp_Name, string sArg_POL_Code)
        {
            //=====
            string sqlText = null;

            switch(sArg_Flag)
            {
                case "EXCLUDE":
                    sqlText = "SELECT * FROM F_SL_QUO_BASIS WHERE QUO_GUBUN = " + "'" + sArg_Quo_Gubun.Trim() + "'" +
                                                                      " AND " + " FRT_DISP_NAME <> " + "'" + sArg_FRT_Disp_Name + "'";
                    break;
                case "ONCE":
                    sqlText = "SELECT * FROM F_SL_QUO_BASIS WHERE QUO_GUBUN = " + "'" + sArg_Quo_Gubun.Trim() + "'" + " AND POL_CODE = " + "'" + sArg_POL_Code.Trim() + "'" +
                                                                     " AND " + " FRT_DISP_NAME = " + "'" + sArg_FRT_Disp_Name + "'";
                    break;
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

    }
}
