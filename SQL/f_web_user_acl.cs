using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_web_user_acl
    {
        public static SqlDataReader get_Web_User_Acl(string sArg_Company_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_WEB_USER_ACL WHERE ACL_CUST_ID = '" + sArg_Company_ID + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
