using System;
using System.Data;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_mail_rating
    {

        public static DataTable get_PTN_Mail_Rating()
        {
            //=====
            string sqlText = null;

            //=====
            DataTable dt_1 = new DataTable();

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_RATING ORDER BY PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_1.Clear();
            dt_1.Load(dr);

            return dt_1;
        }
        public static SqlDataReader get_PTN_Mail_Rating(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Dest_Code)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_RATING WHERE PTN_NAME  = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                            " NATION_ID = " + "'" + sArg_Nation_ID + "'" + " AND " +
                                                            " DEST_CODE = " + "'" + sArg_Dest_Code + "' ";
                                                          

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_PTN_Mail_Rating(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Dest_Code, string sArg_Point_Price, string sArg_Point_Trans, string sArg_Point_Response, string sArg_Point_Account)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIL_RATING ( PTN_NAME, NATION_ID, DEST_CODE, POINT_PRICE, POINT_TRANS, POINT_RESPONSE, POINT_ACCOUNT, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Dest_Code + "'" + " , " +
                        "'" + sArg_Point_Price + "'" + " , " +
                        "'" + sArg_Point_Trans + "'" + " , " +
                        "'" + sArg_Point_Response + "'" + " , " +
                        "'" + sArg_Point_Account + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Mail_Rating(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Dest_Code, string sArg_Point_Price, string sArg_Point_Trans, string sArg_Point_Response, string sArg_Point_Account)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_PTN_MAIL_RATING  SET " +
                      " POINT_PRICE = '" + sArg_Point_Price + "'" + ",  " +
                      " POINT_TRANS = '" + sArg_Point_Trans + "'" + ",  " +
                      " POINT_RESPONSE = '" + sArg_Point_Response + "'" + ",  " +
                      " POINT_ACCOUNT = '" + sArg_Point_Account + "'" + "  " +
                      " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +
                      " AND NATION_ID = '" + sArg_Nation_ID.Trim() + "'" +
                      " AND DEST_CODE = '" + sArg_Dest_Code.Trim() + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }


    }
}
