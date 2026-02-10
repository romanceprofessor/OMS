using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_seaport
    {
        public static SqlDataReader get_PTN_Seaport(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_SEAPORT WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " ORDER BY SEAPORT_ID, SEAPORT_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string delete_PTN_Seaport(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_SEAPORT WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string save_PTN_Seaport(string sArg_PTN_Name, string sArg_Seaport_ID, string sArg_Seaport_Name)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_SEAPORT ( PTN_NAME, SEAPORT_ID, SEAPORT_NAME) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Seaport_ID + "'" + " , " +
                        "'" + sArg_Seaport_Name + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Seaport(string sArg_PTN_Name, string sArg_Seaport_ID, string sArg_Seaport_Name, string sArg_Seaport_Basic_Point)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_SEAPORT ( PTN_NAME, SEAPORT_ID, SEAPORT_NAME, BASIC_POINT) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Seaport_ID + "'" + " , " +
                        "'" + sArg_Seaport_Name + "'" + ", " +
                        "'" + sArg_Seaport_Basic_Point + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Seaport_First(string sArg_PTN_Name, string sArg_Seaport_ID, string sArg_Seaport_Name, string sArg_Seaport_Basic_Point)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_SEAPORT ( PTN_NAME, SEAPORT_ID, SEAPORT_NAME, BASIC_POINT, POINT) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Seaport_ID + "'" + " , " +
                        "'" + sArg_Seaport_Name + "'" + ", " +
                        "'" + sArg_Seaport_Basic_Point + "'" + ", " +
                        "'" + sArg_Seaport_Basic_Point + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Port_Point(string sArg_PTN_Name, string sArg_Point, string sArg_Port_ID)
        {
            //=====
            string sqlText;

            //=====   

            sqlText = "UPDATE F_OM_PTN_SEAPORT  SET " +
                        " POINT = '" + sArg_Point + "'" +
                        " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +
                        " AND SEAPORT_ID = '" + sArg_Port_ID + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

    }
}
