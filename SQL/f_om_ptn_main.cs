using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_om_ptn_main
    {
        public static SqlDataReader get_PTN_Main()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIN ORDER BY NATION_NAME, PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Port_Main(string sArg_Ship_Method)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Ship_Method == "A")
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, B.BASIC_POINT,  " +
                         " A.NOT_USED, B.AIRPORT_ID AS PORT_ID, B.AIRPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " ORDER BY A.NATION_NAME, B.AIRPORT_ID ";
            }
            else
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, B.BASIC_POINT,  " +
                         " A.NOT_USED, B.SEAPORT_ID AS PORT_ID, B.SEAPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " ORDER BY A.NATION_NAME, B.SEAPORT_ID ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Main_Partner_Search(string sArg_Ship_Type)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Ship_Type == "A")
            {
                sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.AIRPORT_ID, B.AIRPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                          " WHERE A.PTN_NAME = B.PTN_NAME " +
                          " ORDER BY CONVERT(DECIMAL, A.AIR_POINT) DESC, A.PTN_NAME ";
            }
            else
            {
                sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.SEAPORT_ID, B.SEAPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                          " WHERE A.PTN_NAME = B.PTN_NAME " +
                          " ORDER BY CONVERT(DECIMAL, A.SEA_POINT) DESC, A.PTN_NAME ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Main_Port_Search(string sArg_Ship_Type, string sArg_Port_ID)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Ship_Type == "A")
            {
                if (sArg_Port_ID == "")
                {
                    sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.AIRPORT_ID, B.AIRPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                              " WHERE A.PTN_NAME = B.PTN_NAME " +
                              " ORDER BY B.AIRPORT_ID, CONVERT(DECIMAL, A.AIR_POINT) DESC, A.PTN_NAME ";
                }
                else
                {
                    sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.AIRPORT_ID, B.AIRPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                              " WHERE A.PTN_NAME = B.PTN_NAME " +
                              " AND B.AIRPORT_ID = '" + sArg_Port_ID + "' " +
                              " ORDER BY B.AIRPORT_ID, CONVERT(DECIMAL, A.AIR_POINT) DESC, A.PTN_NAME ";
                }
            }
            else
            {
                if (sArg_Port_ID == "")
                {
                    sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.SEAPORT_ID, B.SEAPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                              " WHERE A.PTN_NAME = B.PTN_NAME " +
                              " ORDER BY B.SEAPORT_ID, CONVERT(DECIMAL, A.SEA_POINT) DESC, A.PTN_NAME ";
                }
                else
                {
                    sqlText = "SELECT A.PTN_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_POINT, A.SEA_POINT, A.NOT_USED, B.SEAPORT_ID, B.SEAPORT_NAME FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                              " WHERE A.PTN_NAME = B.PTN_NAME " +
                              " AND B.SEAPORT_ID = '" + sArg_Port_ID + "' " +
                              " ORDER BY B.SEAPORT_ID, CONVERT(DECIMAL, A.SEA_POINT) DESC, A.PTN_NAME ";
                }
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Main(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIN WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'" + " ORDER BY NATION_NAME, PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Port_Main(string sArg_Ship_Method, string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Ship_Method == "A")
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, B.BASIC_POINT, " +
                         " A.NOT_USED, B.AIRPORT_ID AS PORT_ID, B.AIRPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " AND PTN_NAME = " + "'" + sArg_PTN_Name + "'" +
                         " ORDER BY A.NATION_NAME, B.AIRPORT_ID ";
            }
            else
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, B.BASIC_POINT, " +
                         " A.NOT_USED, B.SEAPORT_ID AS PORT_ID, B.SEAPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " AND PTN_NAME = " + "'" + sArg_PTN_Name + "'" +
                         " ORDER BY A.NATION_NAME, B.SEAPORT_ID ";
            }           
           
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_PTN_Main_Nation(string sArg_Nation_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIN WHERE NATION_ID = " + "'" + sArg_Nation_ID + "'" + " ORDER BY NATION_NAME, PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_PTN_Main_Port_Nation(string sArg_Ship_Method, string sArg_Nation_ID)
        {
            //=====
            string sqlText;

            //=====
            if (sArg_Ship_Method == "A")
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.AIR_BASIC_POINT AS BASIC_POINT, " +
                         " A.NOT_USED, B.AIRPORT_ID AS PORT_ID, B.AIRPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_AIRPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " AND NATION_ID = " + "'" + sArg_Nation_ID + "'" +
                         " ORDER BY A.NATION_NAME, B.AIRPORT_ID ";
            }
            else
            {
                sqlText = "SELECT A.PTN_NAME, A.NATION_ID, A.NATION_NAME, A.FLOGIS_ID, A.FLOGIS_ENAME, A.SEA_BASIC_POINT AS BASIC_POINT, " +
                         " A.NOT_USED, B.SEAPORT_ID AS PORT_ID, B.SEAPORT_NAME AS PORT_NAME, B.POINT " +
                         " FROM F_OM_PTN_MAIN A, F_OM_PTN_SEAPORT B " +
                         " WHERE A.PTN_NAME = B.PTN_NAME " +
                         " AND NATION_ID = " + "'" + sArg_Nation_ID + "'" +
                         " ORDER BY A.NATION_NAME, B.SEAPORT_ID ";
            }                      

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_PTN_Main(string sArg_PTN_Name, string sArg_Nation_ID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_PTN_MAIN WHERE PTN_NAME  = " + "'" + sArg_PTN_Name + "'" + " AND " +
                                                            " NATION_ID = " + "'" + sArg_Nation_ID + "'" + "     " +
                                                            " ORDER BY NATION_NAME, PTN_NAME ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_PTN_Main(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_Flogis_ID, string sArg_Flogis_Name,
                                           string sArg_Air_Basic_Point, string sArg_Sea_Basic_Point, string sArg_Not_Used)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIN ( PTN_NAME, NATION_ID, NATION_NAME, FLOGIS_ID, FLOGIS_ENAME, AIR_BASIC_POINT, AIR_POINT, SEA_BASIC_POINT, SEA_POINT, NOT_USED, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'" + sArg_Flogis_ID + "'" + " , " +
                        "'" + sArg_Flogis_Name + "'" + " , " +
                        "'" + sArg_Air_Basic_Point + "'" + " , " +
                        "'" + sArg_Air_Basic_Point + "'" + " , " + //===== 초기값 반영
                        "'" + sArg_Sea_Basic_Point + "'" + " , " +
                        "'" + sArg_Sea_Basic_Point + "'" + " , " + //===== 초기값 반영
                        "'" + sArg_Not_Used + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_PTN_Main(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_Flogis_ID, string sArg_Flogis_Name, string sArg_Not_Used)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "INSERT INTO F_OM_PTN_MAIN ( PTN_NAME, NATION_ID, NATION_NAME, FLOGIS_ID, FLOGIS_ENAME, NOT_USED, W_ID, W_DT ) VALUES ( " +
                        "'" + sArg_PTN_Name + "'" + " , " +
                        "'" + sArg_Nation_ID + "'" + " , " +
                        "'" + sArg_Nation_Name + "'" + " , " +
                        "'" + sArg_Flogis_ID + "'" + " , " +
                        "'" + sArg_Flogis_Name + "'" + " , " +                       
                        "'" + sArg_Not_Used + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_PTN_Main(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_Flogis_ID, string sArg_Flogis_Name,
                                           string sArg_Air_Basic_Point, string sArg_Sea_Basic_Point, string sArg_Not_Used)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_PTN_MAIN  SET " +
                      " NATION_ID = '" + sArg_Nation_ID + "'" + " , " +
                      " NATION_NAME = '" + sArg_Nation_Name + "'" + " , " +
                      " FLOGIS_ID = '" + sArg_Flogis_ID + "'" + " , " +
                      " FLOGIS_ENAME = '" + sArg_Flogis_Name + "'" + " , " +
                      " AIR_BASIC_POINT = '" + sArg_Air_Basic_Point + "'" + " , " +
                      " SEA_BASIC_POINT = '" + sArg_Sea_Basic_Point + "'" + " , " +

                      " NOT_USED  = '" + sArg_Not_Used + "'" + " , " +
                      " W_ID = '" + Common.comVarUserID + "'" + " , " +
                      " W_DT = '" + Common.comVarUserDate + "'" + "  " +
                      " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'";
       

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_PTN_Main(string sArg_PTN_Name, string sArg_Nation_ID, string sArg_Nation_Name, string sArg_Flogis_ID, string sArg_Flogis_Name, string sArg_Not_Used)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_PTN_MAIN  SET " +
                      " NATION_ID = '" + sArg_Nation_ID + "'" + " , " +
                      " NATION_NAME = '" + sArg_Nation_Name + "'" + " , " +
                      " FLOGIS_ID = '" + sArg_Flogis_ID + "'" + " , " +
                      " FLOGIS_ENAME = '" + sArg_Flogis_Name + "'" + " , " +                      
                      " NOT_USED  = '" + sArg_Not_Used + "'" + " , " +
                      " W_ID = '" + Common.comVarUserID + "'" + " , " +
                      " W_DT = '" + Common.comVarUserDate + "'" + "  " +
                      " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_PTN_Main(string sArg_PTN_Name, string sArg_Air_Point, string sArg_Sea_Point)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "UPDATE F_OM_PTN_MAIN  SET " +
                      " AIR_POINT = '" + sArg_Air_Point + "'" + " , " +
                      " SEA_POINT = '" + sArg_Sea_Point + "'" + "  " +                    
                      " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_PTN_Port_Main(string sArg_PTN_Name, string sShip_Method, string sArg_Point)
        {
            //=====
            string sqlText;

            //=====   
            if (sShip_Method == "A")
            {
                sqlText = "UPDATE F_OM_PTN_MAIN  SET " +
                          " AIR_POINT = '" + sArg_Point + "'" +                          
                          " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'";
            }
            else
            {
                sqlText = "UPDATE F_OM_PTN_MAIN  SET " +
                          " SEA_POINT = '" + sArg_Point + "'" +
                          " WHERE PTN_NAME = '" + sArg_PTN_Name.Trim() + "'";
            }


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_PTN_Main(string sArg_PTN_Name)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_PTN_MAIN WHERE PTN_NAME = " + "'" + sArg_PTN_Name + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
