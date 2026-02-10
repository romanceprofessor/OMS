using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_web_user
    {
        public static SqlDataReader get_Web_User_Company()
        {
            //=====
            string sqlText;

            //=====           
            sqlText = "SELECT A.USER_ID, A.COMPANY_CODE, B.COMPANY_NAME FROM F_WEB_USER A, F_WEB_COMPANY B WHERE A.COMPANY_CODE = B.COMPANY_ID ORDER BY B.COMPANY_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
