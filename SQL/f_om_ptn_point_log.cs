using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_point_log
    {

        public static SqlDataReader get_PTN_Point_Log(string sArg_PTN_Name, string sArg_Ship_Method)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + "  AND SHIP_METHOD = " + "'" + sArg_Ship_Method + "' ORDER BY W_DT DESC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Port_Point_Log(string sArg_PTN_Name, string sArg_Ship_Method, string sArg_Port_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" +
                "  AND PORT_ID = " + "'" + sArg_Port_ID + "' " +
                "  AND SHIP_METHOD = " + "'" + sArg_Ship_Method + "' " +
                "  ORDER BY W_DT DESC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Point_Log(string sArg_PTN_Name, string sArg_Dest_Code, string sArg_AIR_POL_Code, string sArg_AIR_POD_Code, string sArg_SEA_POL_Code, string sArg_SEA_POD_Code)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" +
                "  AND DEST_CODE = " + "'" + sArg_Dest_Code + "' " +
                "  AND AIR_POL_CODE = " + "'" + sArg_AIR_POL_Code + "' " +
                "  AND AIR_POD_CODE = " + "'" + sArg_AIR_POD_Code + "' " +
                "  AND SEA_POL_CODE = " + "'" + sArg_SEA_POL_Code + "' " +
                "  AND SEA_POD_CODE = " + "'" + sArg_SEA_POD_Code + "' " +
                "  ORDER BY SEND_NO DESC ";
         

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Port_Rating_Log(string sArg_PTN_Name, string sArg_Dest_Code)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Dest_Code != "")
            {
                sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE " +
                    "  PTN_NAME = " + "'" + sArg_PTN_Name + "' " +
                    "  AND DEST_CODE = " + "'" + sArg_Dest_Code + "' " +                  
                    "  ORDER BY SEND_NO DESC";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE " +
                    "  PTN_NAME = " + "'" + sArg_PTN_Name + "' " +
                    "  AND (DEST_CODE = '' OR DEST_CODE IS NULL)" +                   
                    "  ORDER BY SEND_NO DESC";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }    

        public static SqlDataReader get_PTN_Port_Rating_Log(string sArg_PTN_Name, string sArg_Dest_Code, string sArg_Air_Pol_Code, string sArg_Air_Pod_Code, string sArg_Sea_Pol_Code, string sArg_Sea_Pod_Code)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Dest_Code != "")
            {
                sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE " +
                    "  PTN_NAME = " + "'" + sArg_PTN_Name + "' " +
                    "  AND DEST_CODE = " + "'" + sArg_Dest_Code + "' " +
                    "  AND AIR_POL_CODE = " + "'" + sArg_Air_Pol_Code + "' " +
                    "  AND AIR_POD_CODE = " + "'" + sArg_Air_Pod_Code + "' " +
                    "  AND SEA_POL_CODE = " + "'" + sArg_Sea_Pol_Code + "' " +
                    "  AND SEA_POD_CODE = " + "'" + sArg_Sea_Pod_Code + "' " +
                    "  ORDER BY SEND_NO DESC";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_PTN_POINT_LOG WHERE " +
                    "  PTN_NAME = " + "'" + sArg_PTN_Name + "' " +
                    "  AND (DEST_CODE = '' OR DEST_CODE IS NULL)" +
                    "  AND AIR_POL_CODE = " + "'" + sArg_Air_Pol_Code + "' " +
                    "  AND AIR_POD_CODE = " + "'" + sArg_Air_Pod_Code + "' " +
                    "  AND SEA_POL_CODE = " + "'" + sArg_Sea_Pol_Code + "' " +
                    "  AND SEA_POD_CODE = " + "'" + sArg_Sea_Pod_Code + "' " +
                    "  ORDER BY SEND_NO DESC";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }    


        public static string save_PTN_Point_Log(string sArg_PTN_Name, string sArg_Ship_Method, string sArg_plus_name, string sArg_minus_price, string sArg_plus_trans, string sArg_minus_trans,
                                           string sArg_plus_response, string sArg_minus_response, string sArg_plus_account, string sArg_minus_account, string memo)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_POINT_LOG ( PTN_NAME, SHIP_METHOD, PLUS_PRICE, MINUS_PRICE, PLUS_TRANS, MINUS_TRANS, PLUS_RESPONSE, MINUS_RESPONSE, PLUS_ACCOUNT, MINUS_ACCOUNT, MEMO, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Ship_Method + "'" + " , " +
                        "'" + sArg_plus_name + "'" + " , " +
                        "'" + sArg_minus_price + "'" + " , " +
                        "'" + sArg_plus_trans + "'" + " , " +
                        "'" + sArg_minus_trans + "'" + " , " +
                        "'" + sArg_plus_response + "'" + " , " +
                        "'" + sArg_minus_response + "'" + " , " + //===== 초기값 반영
                        "'" + sArg_plus_account + "'" + " , " +
                        "'" + sArg_minus_account + "'" + " , " + //===== 초기값 반영
                        "'" + memo + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Port_Point_Log(string sArg_PTN_Name, string sArg_Ship_Method, string sArg_plus_name, string sArg_minus_price, string sArg_plus_trans, string sArg_minus_trans,
                                           string sArg_plus_response, string sArg_minus_response, string sArg_plus_account, string sArg_minus_account, string sArg_Port_ID, string sArg_Port_Name, string memo)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_POINT_LOG ( PTN_NAME, PORT_ID, PORT_NAME, SHIP_METHOD, PLUS_PRICE, MINUS_PRICE, PLUS_TRANS, MINUS_TRANS, PLUS_RESPONSE, MINUS_RESPONSE, PLUS_ACCOUNT, MINUS_ACCOUNT, MEMO, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Port_ID + "'" + " , " +
                        "'" + sArg_Port_Name + "'" + " , " +
                        "'" + sArg_Ship_Method + "'" + " , " +
                        "'" + sArg_plus_name + "'" + " , " +
                        "'" + sArg_minus_price + "'" + " , " +
                        "'" + sArg_plus_trans + "'" + " , " +
                        "'" + sArg_minus_trans + "'" + " , " +
                        "'" + sArg_plus_response + "'" + " , " +
                        "'" + sArg_minus_response + "'" + " , " + //===== 초기값 반영
                        "'" + sArg_plus_account + "'" + " , " +
                        "'" + sArg_minus_account + "'" + " , " + //===== 초기값 반영
                        "'" + memo + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Port_Rating_Log(string sArg_Send_No, string sArg_PTN_Name, string sArg_Dest_Code, string sArg_plus_name, string sArg_minus_price, string sArg_plus_trans, string sArg_minus_trans,
                                           string sArg_plus_response, string sArg_minus_response, string sArg_plus_account, string sArg_minus_account, string sArg_Score, 
                                           string sArg_Air_Pol_Code, string sArg_Air_Pod_Code, string sArg_Sea_Pol_Code, string sArg_Sea_Pod_Code, string memo)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_POINT_LOG ( SEND_NO, PTN_NAME, DEST_CODE, AIR_POL_CODE, AIR_POD_CODE, SEA_POL_CODE, SEA_POD_CODE, PLUS_PRICE, MINUS_PRICE, PLUS_TRANS, MINUS_TRANS, PLUS_RESPONSE, MINUS_RESPONSE, PLUS_ACCOUNT, MINUS_ACCOUNT, SCORE,  MEMO, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_Send_No + "'" + " , " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Dest_Code + "'" + " , " +
                        "'" + sArg_Air_Pol_Code + "'" + " , " +
                        "'" + sArg_Air_Pod_Code + "'" + " , " +
                        "'" + sArg_Sea_Pol_Code + "'" + " , " +
                        "'" + sArg_Sea_Pod_Code + "'" + " , " +
                        "'" + sArg_plus_name + "'" + " , " +
                        "'" + sArg_minus_price + "'" + " , " +
                        "'" + sArg_plus_trans + "'" + " , " +
                        "'" + sArg_minus_trans + "'" + " , " +
                        "'" + sArg_plus_response + "'" + " , " +
                        "'" + sArg_minus_response + "'" + " , " +
                        "'" + sArg_plus_account + "'" + " , " +
                        "'" + sArg_minus_account + "'" + " , " +
                        "'" + sArg_Score + "'" + " , " + 
                        "'" + memo + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }
    }
}
