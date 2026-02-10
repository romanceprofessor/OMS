
using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_web_info
    {
        public static string delete_Web_Info(string sArg_web_site)
        {
            string sqlText = null;

            sqlText = "DELETE FROM F_OM_WEB_INFO " +
                    "WHERE " +
                    "WEB_SITE = " + "'" + sArg_web_site + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Web_Info_No(string sArg_Web_No)
        {
            string sqlText = null;

            sqlText = "DELETE FROM F_OM_WEB_INFO " +
                    "WHERE " +
                    "WEB_NO = " + "'" + sArg_Web_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        
        public static DataTable get_Web_Info()
        {
            //=====
            DataTable dt_Web_Info = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_WEB_INFO ORDER BY WEB_NO, WEB_SITE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Web_Info.Clear();
            dt_Web_Info.Load(dr);

            return dt_Web_Info;

        }

        public static DataTable get_Web_Info(string sCarr_Liner_Code)
        {
            //=====
            DataTable dt_Web_Info = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_WEB_INFO WHERE CARR_LINER = " + "'" + sCarr_Liner_Code + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Web_Info.Clear();
            dt_Web_Info.Load(dr);

            return dt_Web_Info;

        }

        public static SqlDataReader get_Web_Info_1(string sCarr_Liner_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_WEB_INFO WHERE CARR_LINER = " + "'" + sCarr_Liner_Code + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_Info_No(string sArg_Web_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_WEB_INFO WHERE WEB_NO = " + "'" + sArg_Web_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Web_Info_Max_No()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_WEB_INFO ORDER BY WEB_NO DESC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static int insert_Web_Info( string sArg_Web_No, string sArg_web_site, string sArg_web_url, string sArg_web_id, 
                                              string sArg_web_company_id, string sArg_web_password, string sArg_carr_liner)
        {
            string sqlText = null;

            sqlText = "INSERT INTO F_OM_WEB_INFO (WEB_NO, WEB_SITE, WEB_URL, WEB_ID, WEB_COMPANY_ID, WEB_PASSWORD, CARR_LINER" +
                ") VALUES (" +
                "'" + sArg_Web_No + "'" + "," +
                "'" + sArg_web_site + "'" + "," +
                "'" + sArg_web_url + "'" + "," +
                "'" + sArg_web_id + "'" + "," +
                "'" + sArg_web_company_id + "'" + "," +
                "'" + sArg_web_password + "'" + "," +
                "'" + sArg_carr_liner + "'" + ")";

            int iResult = Common.DataReaderExcInsertUpdate(sqlText);

            return iResult;
                           
        }

        public static string update_Web_Info(string sArg_Web_No, string sArg_Web_Site, string sArg_Web_Url, string sArg_Web_ID, string sArg_Web_Company_ID, string sArg_Web_Password, string sArg_Carr_Liner)
        {
            string sqlText = null;

            //=====
            int checkSql = 0;

            //=====   
            sqlText = "UPDATE F_OM_WEB_INFO  SET " +
                                              " WEB_SITE = '" + sArg_Web_Site + "'" + " , " +
                                              " WEB_URL = '" + sArg_Web_Url + "'" + " , " +
                                              " WEB_ID = '" + sArg_Web_ID + "'" + " , " +
                                              " WEB_COMPANY_ID = '" + sArg_Web_Company_ID + "'" + " , " +
                                              " WEB_PASSWORD = '" + sArg_Web_Password + "'" + " , " +
                                              " CARR_LINER = '" + sArg_Carr_Liner + "'" + "  " +
                                              " WHERE WEB_NO='" + sArg_Web_No + "' ";

            checkSql = Common.DataReaderExcInsertUpdate(sqlText);

            if (checkSql == 0)
            {
                return "";
            }
            else
            {
                return "MODIFY";
            }
        }

        public static DataTable selectOne_Web_Info ( string sArg_web_site )
        {
            DataTable dt_Web_Info = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_OM_WEB_INFO WHERE WEB_SITE = " + "'" + sArg_web_site + "'";

            SqlDataReader dr_1 = Common.DataReaderConnectExcute(sqlText);

            dt_Web_Info.Clear();
            dt_Web_Info.Load(dr_1);

            return dt_Web_Info;
        }



    }
}
