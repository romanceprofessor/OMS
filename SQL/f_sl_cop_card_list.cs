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
    public class f_sl_cop_card_list
    {

        public static SqlDataReader get_User(string sArg_UserName)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CARD_LIST WHERE DIVISION LIKE '%" + sArg_UserName + "%'" + " ORDER BY CARD_NUMBER DESC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Category()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT DISTINCT CATEGORY FROM F_SL_COP_CARD_LIST ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Division(string sArg_Category, string sArg_Division)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT DISTINCT DIVISION FROM F_SL_COP_CARD_LIST WHERE CATEGORY = '" + sArg_Category + "'" + " AND DIVISION LIKE '%" + sArg_Division + "%'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Division_dt(string sArg_Category, string sArg_Division)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_CO_USER WHERE USER_KNAME IN ( " +
                      "SELECT DISTINCT DIVISION FROM F_SL_COP_CARD_LIST WHERE CATEGORY = '" + sArg_Category + "'" + " AND " + 
                                                                            " DIVISION LIKE '%" + sArg_Division + "%'" +
                      ")";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            DataTable dt = new DataTable();

            dt.Clear();
            dt.Load(dr);

            return dt;
        }

        public static DataTable get_Division_dt_NOT_IN_User(string sArg_Category, string sArg_Division, string sArg_User_K_Name)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_CO_USER WHERE USER_KNAME IN ( " +
                      "SELECT DISTINCT DIVISION FROM F_SL_COP_CARD_LIST WHERE CATEGORY = '" + sArg_Category + "'" + " AND " + 
                                                                            " DIVISION LIKE '%" + sArg_Division + "%'" + " AND " + 
                                                                            " DIVISION NOT IN ( '" + sArg_User_K_Name + "') " +
                      ")";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            DataTable dt = new DataTable();

            dt.Clear();
            dt.Load(dr);

            return dt;
        }



        public static SqlDataReader get_Card_Number(string sArg_Category, string sArg_Division, string sArg_OrderBy)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CARD_LIST WHERE " +
                                   " CATEGORY = '" + sArg_Category + "'" + " AND " +
                                   " DIVISION LIKE '%" + sArg_Division + "%'" +
                                   " ORDER BY CARD_NUMBER " + sArg_OrderBy;

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

    }
}
