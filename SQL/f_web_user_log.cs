using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_web_user_log
    {
        public static SqlDataReader get_Web_User_Log()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_WEB_USER_LOG ORDER BY LOGIN_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_Company_Kakao()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT USER_COMPANY FROM F_WEB_USER_LOG WHERE USER_ID = '[KAKAO TALK]' GROUP BY USER_COMPANY ORDER BY USER_COMPANY ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_User_Log(string sArg_User_ID, string sArg_Login_Date, string sArg_Forman_IP)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Forman_IP == "Y")
            {
                sqlText = "SELECT COUNT(USER_ID) AS DATA_COUNT FROM F_WEB_USER_LOG WHERE USER_ID = '" + sArg_User_ID + "' AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
            }
            else
            {
                sqlText = "SELECT COUNT(USER_ID) AS DATA_COUNT FROM F_WEB_USER_LOG ";
                sqlText = sqlText + " WHERE USER_ID = '" + sArg_User_ID + "' ";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
                sqlText = sqlText + " AND NOT IP_ADDRESS LIKE '203.242.218%' ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_User_Log_Kakao(string sArg_Company_Name, string sArg_Login_Date, string sArg_Forman_IP)
        {
            //=====
            string sqlText;

            //=====            
            if (sArg_Forman_IP == "Y")
            {
                sqlText = "SELECT COUNT(USER_ID) AS DATA_COUNT FROM F_WEB_USER_LOG WHERE USER_ID = '[KAKAO TALK]' ";
                sqlText = sqlText + " AND USER_COMPANY = '" + sArg_Company_Name + "'";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
            }
            else
            {
                sqlText = "SELECT COUNT(USER_ID) AS DATA_COUNT FROM F_WEB_USER_LOG WHERE USER_ID = '[KAKAO TALK]' ";
                sqlText = sqlText + " AND USER_COMPANY = '" + sArg_Company_Name + "'";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
                sqlText = sqlText + " AND NOT IP_ADDRESS LIKE '203.242.218%' ";
            }

            
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_User_Log_List(string sArg_User_ID, string sArg_Login_Date, string sArg_Forman_IP)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Forman_IP == "Y")
            {
                sqlText = "SELECT * FROM F_WEB_USER_LOG WHERE USER_ID = '" + sArg_User_ID + "' AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%' ORDER BY LOGIN_DATE DESC";
            }
            else
            {
                sqlText = "SELECT * FROM F_WEB_USER_LOG ";
                sqlText = sqlText + " WHERE USER_ID = '" + sArg_User_ID + "' ";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
                sqlText = sqlText + " AND NOT IP_ADDRESS LIKE '203.242.218%' ORDER BY LOGIN_DATE DESC";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_User_Log_List_Kakao(string sArg_Company_Name, string sArg_Login_Date, string sArg_Forman_IP)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Forman_IP == "Y")
            {
                sqlText = "SELECT * FROM F_WEB_USER_LOG WHERE USER_ID = '[KAKAO TALK]' ";
                sqlText = sqlText + " AND USER_COMPANY = '" + sArg_Company_Name + "'";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%' ORDER BY LOGIN_DATE DESC";                
            }
            else
            {
                sqlText = "SELECT * FROM F_WEB_USER_LOG WHERE USER_ID = '[KAKAO TALK]' ";
                sqlText = sqlText + " AND USER_COMPANY = '" + sArg_Company_Name + "'";
                sqlText = sqlText + " AND LOGIN_DATE LIKE '" + sArg_Login_Date + "%'";
                sqlText = sqlText + " AND NOT IP_ADDRESS LIKE '203.242.218%' ORDER BY LOGIN_DATE DESC";               
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
    }
}
