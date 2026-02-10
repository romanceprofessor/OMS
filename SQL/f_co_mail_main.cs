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
    class f_co_mail_main
    {
        public static DataTable dt_Mail = new DataTable();
        static string sqlText = null;

        public static DataTable get_Mail_Group(string sArg_UserID)
        {
            sqlText = "SELECT * FROM F_CO_MAIL_MAIN WHERE USER_ID = '"+ sArg_UserID +"'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Mail.Clear();
            dt_Mail.Load(dr);
            return dt_Mail;
        }

        public static string create_Mail_Group(string sArg_Module_F, string sArg_Grp_Text)
        {
            sqlText = "INSERT INTO F_CO_MAIL_MAIN ( USER_ID, MODULE_F, GRP_T, W_ID, W_DT) VALUES ( " +
                         "'" + Common.comVarUserID + "'" + " , " +
                         "'" + sArg_Module_F + "'" + " , " +
                         "'" + sArg_Grp_Text + "'" + " , " +
                         "'" + Common.comVarUserID + "'" + " , " +
                         "'" + Common.comVarUserDate + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }

        public static string delete_Mail_Group(string sArg_Grp_t)
        {
            sqlText = "DELETE FROM F_CO_MAIL_MAIN WHERE GRP_T = '" + sArg_Grp_t + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "DELETE";
        }


        public static string check_Data(string sArg_sGrp_T)
        {
            string chkData = null;

            DataRow[] rows = dt_Mail.Select("GRP_T = " + "'" + sArg_sGrp_T + "'");
            if (rows.Length == 0)
                chkData = "";
            else
                chkData = rows[0]["GRP_T"].ToString();

            return chkData;
        }

    }
}
