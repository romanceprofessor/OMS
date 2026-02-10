using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_mail_body
    {
        public static SqlDataReader get_PTN_Mail_Body( string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE StopFlag='" + sArg_Type + "' ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Partner_Name( string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT PTN_NAME FROM F_OM_PTN_MAIL_BODY WHERE StopFlag='" + sArg_Type + "' GROUP BY PTN_NAME ORDER BY PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Partner_Name(string sArg_PTNname, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE StopFlag='" + sArg_Type + "' AND NOT_USED!='Y' AND PTN_NAME='" + sArg_PTNname + "'   ORDER BY PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader get_PTN_Mail_Nation_Name(string sArg_Nationname, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE StopFlag='" + sArg_Type + "' AND NOT_USED!='Y' AND nation_NAME='" + sArg_Nationname + "'   ORDER BY PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static SqlDataReader get_PTN_Mail_Partner_Name_Group_By(string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT PTN_NAME, NATION_ID, NATION_NAME, DEST_CODE, DEST_NAME, FLOGIS_CODE, NOT_USED  FROM F_OM_PTN_MAIL_BODY WHERE StopFlag='" + sArg_Type + "' GROUP BY PTN_NAME, NATION_ID, NATION_NAME, DEST_CODE, DEST_NAME, FLOGIS_CODE, NOT_USED ORDER BY NATION_NAME, PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Data(string sArg_Group_ID, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE GROUP_DATA LIKE '%" + sArg_Group_ID + "%' AND StopFlag='" + sArg_Type + "' ORDER BY NATION_NAME, PTN_NAME, DEST_CODE, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Data_count(string sArg_Group_ID, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT count(*) as sCount FROM F_OM_PTN_MAIL_BODY WHERE GROUP_DATA LIKE '%" + sArg_Group_ID + "%' AND StopFlag='" + sArg_Type + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Group_Data(string sArg_PTN_Name, string sArg_Email, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME  = " + "'" + sArg_PTN_Name + "'" + " AND  StopFlag='" + sArg_Type + "' AND" +
                                                            " EMAIL = " + "'" + sArg_Email + "'" + "     " +
                                                            " ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_GroupBy_PTNname(string sArg_Group_ID, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT ptn_name FROM F_OM_PTN_MAIL_BODY WHERE GROUP_DATA LIKE '%" + sArg_Group_ID + "%' AND StopFlag='" + sArg_Type + "' group by ptn_name ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_GroupBy_PTNname_Data(string sArg_Group_ID, string sArg_PtnName, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE GROUP_DATA LIKE '%" + sArg_Group_ID + "%' AND   StopFlag='" + sArg_Type + "' AND PTN_NAME='" + sArg_PtnName + "'  ORDER BY NATION_NAME, PTN_NAME, DEST_CODE, PIC, CHECK_REP ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_GroupBy_PTNname_DataCHK(string sArg_Group_ID, string sArg_PtnName, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE GROUP_DATA LIKE '%" + sArg_Group_ID + "%' AND   StopFlag='" + sArg_Type + "' AND CHECK_REP='Y' AND PTN_NAME='" + sArg_PtnName + "' ORDER BY NATION_NAME, PTN_NAME, DEST_CODE, PIC, CHECK_REP ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Body_CHK(string sArg_Email)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE email='" + sArg_Email + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Body_NationID(string sNationName)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM f_co_nation WHERE REPLACE(UPPER(nation_name), ' ', '') LIKE '%" + sNationName + "%'  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

  

        public static SqlDataReader get_PTN_Mail_Body(string pop_Nation_ID, string pop_Nation_ID2, string pop_Nation_ID3, string pop_Nation_ID4, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY ";

            if (pop_Nation_ID != "" || pop_Nation_ID2 != "" || pop_Nation_ID3 != "" || pop_Nation_ID4 != "")
                sqlText = sqlText + " where    StopFlag='" + sArg_Type + "' AND";

            if (pop_Nation_ID != "")
                sqlText = sqlText + " NATION_ID = '" + pop_Nation_ID + "'";

            if (pop_Nation_ID != "" && pop_Nation_ID2 != "")
                sqlText = sqlText + " OR NATION_ID = '" + pop_Nation_ID2 + "'";
            else if (pop_Nation_ID == "" && pop_Nation_ID2 != "")         
                    sqlText = sqlText + " NATION_ID = '" + pop_Nation_ID2 + "'";

            if (pop_Nation_ID == "" && pop_Nation_ID2 == "" && pop_Nation_ID3 != "")
                sqlText = sqlText + " NATION_ID = '" + pop_Nation_ID3 + "'";
            else if ((pop_Nation_ID != "" || pop_Nation_ID2 != "") && pop_Nation_ID3 != "")
                    sqlText = sqlText + "OR NATION_ID = '" + pop_Nation_ID3 + "'";

            if (pop_Nation_ID == "" && pop_Nation_ID2 == "" && pop_Nation_ID3 == "" && pop_Nation_ID4 != "")
                sqlText = sqlText + " NATION_ID = '" + pop_Nation_ID4 + "'";
            else if ((pop_Nation_ID != "" || pop_Nation_ID2 != "" || pop_Nation_ID3 != "") && pop_Nation_ID4 != "")
                    sqlText = sqlText + " OR NATION_ID = '" + pop_Nation_ID4 + "'";

            sqlText = sqlText + " ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Body(string sArg_PTN_Name, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " AND StopFlag='" + sArg_Type + "' ORDER BY NATION_NAME, PTN_NAME, PIC ";
            
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Body_Dest(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Dest_Code, string sArg_Email, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE  StopFlag='" + sArg_Type + "' AND PTN_NAME = " + "'" + sArg_PTN_Name + "'" +
                                                 " AND NATION_ID = " + "'" + sArg_Nation_ID + "'" +
                                                 " AND DEST_CODE = " + "'" + sArg_Dest_Code + "'" +
                                                 " AND EMAIL = " + "'" + sArg_Email + "'" + 
                                                 " ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



        public static SqlDataReader get_PTN_Mail_Body(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME  = " + "'" + sArg_PTN_Name + "'" + " AND  StopFlag='" + sArg_Type + "' AND  " +
                                                            " NATION_ID = " + "'" + sArg_Nation_ID + "'" + "     " +
                                                            " ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        

        public static SqlDataReader get_PTN_Mail_Body_1(string sArg_Mail_Address, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE EMAIL = " + "'" + sArg_Mail_Address + "' AND  StopFlag='" + sArg_Type + "'  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Mail_Body_Nation(string sArg_Nation_ID, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIL_BODY WHERE  StopFlag='" + sArg_Type + "' AND  NATION_ID = " + "'" + sArg_Nation_ID + "'" + " ORDER BY NATION_NAME, PTN_NAME, PIC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
      

        public static string save_PTN_Mail_Body_Dest(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_Dest_Code ,string sArg_Rep, string sArg_Dest_Name, 
                                         string sArg_Flogis_ID, string sArg_Flogis_Name, string sArg_Chk_WCA, string sArg_Chk_WPA, string sArg_Chk_CQR, string sArg_Chk_PFI,
                                         string sArg_Chk_AA, string sArg_Chk_PPL, string sArg_Chk_CLN, string sArg_Chk_JCNET,
                                         string sArg_Chk_Not_Send, string sArg_Chk_Not_Used, string sArg_PIC, string sArg_EMail_Address, string sArg_Group_Data, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIL_BODY ( PTN_NAME, NATION_ID, NATION_NAME, CHECK_REP, DEST_CODE, DEST_NAME, FLOGIS_CODE, FLOGIS_NAME, " +
                        " CHECK_WCA, CHECK_WPA, CHECK_CQR, CHECK_PFI, CHECK_AA, CHECK_PPL, CHECK_CLN, CHECK_JCNET, Not_Used, Not_Send,  StopFlag, PIC, EMAIL, GROUP_DATA, W_ID, W_DT ) " +
                        " VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'" + sArg_Rep + "'" + " , " +
                        "'" + sArg_Dest_Code + "'" + " , " +
                        "'" + sArg_Dest_Name + "'" + " , " +
                        "'" + sArg_Flogis_ID + "'" + " , " +
                        "'" + sArg_Flogis_Name + "'" + " , " +
                        "'" + sArg_Chk_WCA + "'" + " , " +
                        "'" + sArg_Chk_WPA + "'" + " , " +
                        "'" + sArg_Chk_CQR + "'" + " , " +
                        "'" + sArg_Chk_PFI + "'" + " , " +
                        "'" + sArg_Chk_AA + "'" + " , " +
                        "'" + sArg_Chk_PPL + "'" + " , " +
                        "'" + sArg_Chk_CLN + "'" + " , " +
                        "'" + sArg_Chk_JCNET + "'" + " , " +
                        "'" + sArg_Chk_Not_Used + "'" + " , " +
                        "'" + sArg_Chk_Not_Send + "'" + " , " +
                        "'" + sArg_Type + "'" + " , " +
                        "'" + sArg_PIC + "'" + " , " +
                        "'" + sArg_EMail_Address + "'" + " , " +
                        "'" + sArg_Group_Data + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Mail_Body(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PIC, string sArg_EMail_Address)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIL_BODY ( PTN_NAME, NATION_ID, NATION_NAME, StopFlag, PIC, EMAIL, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'1'" + " , " +
                        "'" + sArg_PIC + "'" + " , " +
                        "'" + sArg_EMail_Address + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Group_Main(string sArg_PTN_Name, string sArg_PIC_Name, string sArg_EMail_Address, string sArg_Group_Data)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_PTN_MAIL_BODY  SET " +
                      " GROUP_DATA = '" + sArg_Group_Data + "'" + "  " +                   
                      " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +                      
                      " AND EMAIL = '" + sArg_EMail_Address.Trim() + "'" +
                      " AND pic = '" + sArg_PIC_Name.Trim() + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }


        public static string update_PTN_Mail_Body_Dest(string sArg_PTN_Name, string sArg_Naion_ID, string sArg_Dest_Code, string sArg_Rep, 
                                         string sArg_Flogis_ID, string sArg_Flogis_Name, 
                                         string sArg_Chk_WCA, string sArg_Chk_WPA, string sArg_Chk_CQR, string sArg_Chk_PFI,
                                         string sArg_Chk_AA, string sArg_Chk_PPL, string sArg_Chk_CLN, string sArg_Chk_JCNET,
                                         string sArg_Chk_Not_Send, string sArg_Chk_Not_Used, string sArg_Email, string sArg_Type)
        {
            //=====
            string sqlText;

            //=====   
            if (sArg_Dest_Code == "")
            {
                sqlText = "UPDATE F_OM_PTN_MAIL_BODY  SET " +
                          " FLOGIS_CODE = '" + sArg_Flogis_ID + "'" + ",  " +
                          " FLOGIS_NAME = '" + sArg_Flogis_Name + "'" + ",  " +
                          " CHECK_REP = '" + sArg_Rep + "'" + ",  " +
                          " CHECK_WCA = '" + sArg_Chk_WCA + "'" + ",  " +
                          " CHECK_WPA = '" + sArg_Chk_WPA + "'" + ",  " +
                          " CHECK_CQR = '" + sArg_Chk_CQR + "'" + ",  " +
                          " CHECK_PFI = '" + sArg_Chk_PFI + "'" + ",  " +
                          " CHECK_AA = '" + sArg_Chk_AA + "'" + ",  " +
                          " CHECK_PPL = '" + sArg_Chk_PPL + "'" + ",  " +
                          " CHECK_CLN = '" + sArg_Chk_CLN + "'" + ",  " +
                          " CHECK_JCNET = '" + sArg_Chk_JCNET + "'" + ",  " +
                          " NOT_USED = '" + sArg_Chk_Not_Used + "'" + ",  " +
                          " NOT_SEND = '" + sArg_Chk_Not_Send + "'" + "  " +
                          " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +
                          " AND NATION_ID = '" + sArg_Naion_ID.Trim() + "' " +
                          " AND (DEST_CODE = '' OR DEST_CODE IS NULL) AND EMAIL='" + sArg_Email + "' AND stopFlag='" + sArg_Type + "'";
            }
            else
            {
                sqlText = "UPDATE F_OM_PTN_MAIL_BODY  SET " +
                          " FLOGIS_CODE = '" + sArg_Flogis_ID + "'" + ",  " +
                          " FLOGIS_NAME = '" + sArg_Flogis_Name + "'" + ",  " +
                          " CHECK_REP = '" + sArg_Rep + "'" + ",  " +
                          " CHECK_WCA = '" + sArg_Chk_WCA + "'" + ",  " +
                          " CHECK_WPA = '" + sArg_Chk_WPA + "'" + ",  " +
                          " CHECK_CQR = '" + sArg_Chk_CQR + "'" + ",  " +
                          " CHECK_PFI = '" + sArg_Chk_PFI + "'" + ",  " +
                          " CHECK_AA = '" + sArg_Chk_AA + "'" + ",  " +
                          " CHECK_PPL = '" + sArg_Chk_PPL + "'" + ",  " +
                          " CHECK_CLN = '" + sArg_Chk_CLN + "'" + ",  " +
                          " CHECK_JCNET = '" + sArg_Chk_JCNET + "'" + ",  " +
                          " NOT_USED = '" + sArg_Chk_Not_Used + "'" + ",  " +
                          " NOT_SEND = '" + sArg_Chk_Not_Send + "'" + "  " +
                          " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'" +
                          " AND NATION_ID = '" + sArg_Naion_ID.Trim() + "' " +
                          " AND DEST_CODE = '" + sArg_Dest_Code.Trim() + "' AND  EMAIL='" + sArg_Email + "' AND stopFlag='" + sArg_Type + "'";
            }


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_PTN_Mail_Body(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Body(string sArg_PTN_Name, string sArg_Nation_ID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                         " NATION_ID = " + "'" + sArg_Nation_ID + "'";
                                                        

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Body(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_PIC)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                         " NATION_ID = " + "'" + sArg_Nation_ID + "'" + " AND " +
                                                         " PIC       = " + "'" + sArg_PIC + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_PTN_Mail_Body_Dest(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Dest_Code, string sArg_Email, string sArg_Type)
        {
            //=====
            string sqlText;

            if (sArg_Dest_Code != "")
            {
                sqlText = "DELETE FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                             " NATION_ID = " + "'" + sArg_Nation_ID + "'" + " AND " +
                                                             " DEST_CODE = " + "'" + sArg_Dest_Code + "'" + " AND " +
                                                             " stopFlag  = " + "'" + sArg_Type + "'" + " AND " +
                                                             " EMAIL       = " + "'" + sArg_Email + "'";
            }
            else
            {
                sqlText = "DELETE FROM F_OM_PTN_MAIL_BODY WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                             " NATION_ID = " + "'" + sArg_Nation_ID + "'" + " AND " +
                                                             " stopFlag  = " + "'" + sArg_Type + "'" + " AND " +
                                                             " (DEST_CODE = '' OR DEST_CODE IS NULL) AND " +
                                                             " EMAIL       = " + "'" + sArg_Email + "'";            
            }

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }








    
    }
}
