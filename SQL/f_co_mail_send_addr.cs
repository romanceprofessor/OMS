using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    class f_co_mail_send_addr
    {
        public static DataTable dt_Mail = new DataTable();
        public static DataTable dt_Mail2 = new DataTable();
        static string sqlText = null;

        public static DataTable get_Mail_S(string sArg_UserID, string sArg_Grp_T)
        {
            sqlText = "SELECT * FROM F_CO_MAIL_SEND_ADDR WHERE USER_ID = '" + sArg_UserID + "' AND GRP_T = '" + sArg_Grp_T + "' AND MAIL_SEND_TYPE = 'S'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Mail.Clear();
            dt_Mail.Load(dr);
            return dt_Mail;
        }

        public static DataTable get_Mail_R(string sArg_UserID, string sArg_Grp_T)
        {
            sqlText = "SELECT * FROM F_CO_MAIL_SEND_ADDR WHERE USER_ID = '" + sArg_UserID + "' AND GRP_T = '" + sArg_Grp_T + "' AND MAIL_SEND_TYPE = 'R'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            dt_Mail2.Clear();
            dt_Mail2.Load(dr);
            return dt_Mail2;
        }

       
        public static DataTable get_Cell_S(string sArg_grp_t)
        {
            sqlText = "SELECT * FROM F_CO_MAIL_SEND_ADDR WHERE GRP_T = '" + sArg_grp_t + "' AND MAIL_SEND_TYPE = 'S'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            dt_Mail.Clear();
            dt_Mail.Load(dr);
            return dt_Mail;
        }

        public static DataTable get_Cell_R(string sArg_grp_t)
        {
            sqlText = "SELECT * FROM F_CO_MAIL_SEND_ADDR WHERE GRP_T = '" + sArg_grp_t + "' AND MAIL_SEND_TYPE = 'R'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            dt_Mail2.Clear();
            dt_Mail2.Load(dr);
            return dt_Mail2;
        }

       
        public static String create_S(string sArg_UserID, string sArg_Module_f, string sArg_Group_Text, 
                                      string sArg_Seq, string sArg_Mail_Addr)
        {
            sqlText = "INSERT INTO F_CO_MAIL_SEND_ADDR ( USER_ID, MODULE_F, GRP_T, SEQ, MAIL_SEND_TYPE, MAIL_ADDR) VALUES ( " +
                       "'" + sArg_UserID + "'" + " , " +
                       "'" + sArg_Module_f  + "'" + " , " +
                       "'" + sArg_Group_Text + "'" + " , " +
                       "'" + sArg_Seq + "'" + " , " +
                       "'S'" + " , " +
                       "'" + sArg_Mail_Addr + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "Create";
        }

        public static String create_R(string sArg_UserID, string sArg_Module_f, string sArg_Group_Text,
                                      string sArg_Seq, string sArg_Mail_Addr)
        {
            sqlText = "INSERT INTO F_CO_MAIL_SEND_ADDR ( USER_ID, MODULE_F, GRP_T, SEQ, MAIL_SEND_TYPE, MAIL_ADDR) VALUES ( " +
                       "'" + sArg_UserID + "'" + " , " +
                       "'" + sArg_Module_f + "'" + " , " +
                       "'" + sArg_Group_Text + "'" + " , " +
                       "'" + sArg_Seq + "'" + " , " +
                       "'R'" + " , " +
                       "'" + sArg_Mail_Addr + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);
            return "Create";
        }

        public static string delete_S(string sArg_UserID, string sArg_Grp_t)
        {
            sqlText = "DELETE FROM F_CO_MAIL_SEND_ADDR WHERE USER_ID = '" + sArg_UserID + "' AND MAIL_SEND_TYPE = 'S' AND GRP_T = '" + sArg_Grp_t + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "DELETE";
        }

        public static string delete_R(string sArg_UserID, string sArg_Grp_t)
        {
            sqlText = "DELETE FROM F_CO_MAIL_SEND_ADDR " +
                      " WHERE USER_ID = '" + sArg_UserID + "' " +
                      " AND MAIL_SEND_TYPE = 'R' " + 
                      " AND GRP_T = '" + sArg_Grp_t + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "DELETE";
        }

        public static string delete()
        {
            sqlText = "DELETE FROM F_CO_MAIL_SEND_ADDR " +
                      "WHERE USER_ID = 'DYK'" +
            Common.DataReaderExcInsertUpdate(sqlText);
            return "DELETE";
        }

    }
}
