using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_web_company
    {
        public static SqlDataReader get_Web_Company()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_WEB_COMPANY ORDER BY COMPANY_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

    }
}
