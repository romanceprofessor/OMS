using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_mail_group
    {
        public static SqlDataReader get_PTN_Mail_Group_ID(string sArg_Mail_No)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_GROUP WHERE GROUP_MAIL_ID LIKE '%" + sArg_Mail_No + "%' ORDER BY GROUP_MAIL_ID DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Data(string sUserID, string sArg_Type)
        {
            //=====
            string sqlText;
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_GROUP WHERE STOP_FLAG =  '" + sArg_Type + "' ORDER BY GROUP_MAIL_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Body()
        {
            //=====
            string sqlText;

            //=====
            sqlText = " SELECT W_ID, GROUP_MAIL_ID, GROUP_MAIL_NAME FROM F_OM_PTN_MAIL_GROUP ORDER BY GROUP_MAIL_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Body_STOP()
        {
            //=====
            string sqlText;

            //=====
            sqlText = " SELECT  ptn_name, email, memo FROM F_OM_PTN_MAIL_BODY ORDER BY MEMO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Body2(string sUserID)
        {
            //=====
            string sqlText;
            string sqlSUB = "";
            if ((sUserID=="LSS" || sUserID=="DEV"))
            {
                sqlSUB = "1=1";
            }
            else
            {
                sqlSUB = "W_ID='" + sUserID + "'";
            }

            sqlText = " SELECT W_ID, GROUP_MAIL_ID, GROUP_MAIL_NAME FROM F_OM_PTN_MAIL_GROUP WHERE " + sqlSUB + " ORDER BY GROUP_MAIL_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_PTN_Mail_Group(string sArg_Group_Mail_ID, string sArg_Group_Mail_Name, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIL_GROUP ( GROUP_MAIL_ID, GROUP_MAIL_NAME, STOP_FLAG, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Group_Mail_ID + "'" + " , " +
                        "'" + sArg_Group_Mail_Name + "'" + " , " +
                        "'" + sArg_Type + "'" + " , " +                     
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string delete_PTN_Mail_Group(string sArg_Group_Mail_ID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_MAIL_GROUP WHERE GROUP_MAIL_ID = " + "'" + sArg_Group_Mail_ID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }


        public static bool get_PTN_Mail_STOPCHECK(string sArg_mail)
        {
            string sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE REPLACE(UPPER(EMAIL), ' ', '') = '" + sArg_mail.ToUpper().Replace(" ", "") + "'";


            using (SqlDataReader dr = Common.DataReaderConnectExcute(sqlText))
            {
                return dr.HasRows; // 결과가 있으면 true, 없으면 false
            }
        }
    }
}
