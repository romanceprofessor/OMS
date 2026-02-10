
using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    //=====
    public class f_om_tel_call
    {
        //=====
        public static DataTable get_TEL_Call(string sArg_CUST_TEL_No)
        {
            //=====
            DataTable dt_Tel_Call = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TEL_CALL WHERE CUST_TEL_NO = " + "'" + sArg_CUST_TEL_No + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Tel_Call.Clear();
            dt_Tel_Call.Load(dr);

            return dt_Tel_Call;

        }

        public static DataTable get_TEL_Call_1(string sArg_CUST_TEL_No)
        {
            //=====
            DataTable dt_Tel_Call = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TEL_CALL WHERE CUST_TEL_NO = " + "'" + sArg_CUST_TEL_No + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Tel_Call.Clear();
            dt_Tel_Call.Load(dr);

            return dt_Tel_Call;

        }

    }
}
