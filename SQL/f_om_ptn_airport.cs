using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_airport
    {
        public static SqlDataReader get_PTN_Airport(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_AIRPORT WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " ORDER BY AIRPORT_ID, AIRPORT_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string delete_PTN_Airport(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_AIRPORT WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" ;


            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string save_PTN_Airport(string sArg_PTN_Name, string sArg_Airport_ID, string sArg_Airport_Name)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_AIRPORT ( PTN_NAME, AIRPORT_ID, AIRPORT_NAME) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Airport_ID + "'" + " , " +
                        "'" + sArg_Airport_Name + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Airport(string sArg_PTN_Name, string sArg_Airport_ID, string sArg_Airport_Name, string sArg_Airport_Basic_Point)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_AIRPORT ( PTN_NAME, AIRPORT_ID, AIRPORT_NAME, BASIC_POINT) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Airport_ID + "'" + " , " +
                        "'" + sArg_Airport_Name + "'" + ", " +
                        "'" + sArg_Airport_Basic_Point + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Airport_First(string sArg_PTN_Name, string sArg_Airport_ID, string sArg_Airport_Name, string sArg_Airport_Basic_Point)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_AIRPORT ( PTN_NAME, AIRPORT_ID, AIRPORT_NAME, BASIC_POINT, POINT) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Airport_ID + "'" + " , " +
                        "'" + sArg_Airport_Name + "'" + ", " +
                        "'" + sArg_Airport_Basic_Point + "'" + ", " +
                        "'" + sArg_Airport_Basic_Point + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Port_Point(string sArg_PTN_Name, string sArg_Point, string sArg_Port_ID)
        {
            //=====
            string sqlText;

            //=====   
           
            sqlText = "UPDATE F_OM_PTN_AIRPORT  SET " +
                        " POINT = '" + sArg_Point + "'" +
                        " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +
                        " AND AIRPORT_ID = '" + sArg_Port_ID + "'";
          

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }
    }
}
