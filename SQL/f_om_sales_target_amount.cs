using System;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;
namespace OMS.SQL
{
    public class f_om_sales_target_amount
    {
        public static SqlDataReader get_Sales_Target_Amount(string sArg_YYYY, string sArg_Flag, string sArg_Dept)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_SALES_TARGET_AMOUNT WHERE YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT = " + "'" + sArg_Dept + "'";
                                               
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Target_Amount_GroupBy(string sArg_YYYY, string sArg_Flag)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT YYYY, GUBUN, " +
                            " SUM(CONVERT(FLOAT, M1)) AS M1, SUM(CONVERT(FLOAT, M2)) AS M2, SUM(CONVERT(FLOAT, M3)) AS M3, SUM(CONVERT(FLOAT, M4)) AS M4, SUM(CONVERT(FLOAT, M5)) AS M5," + 
                            " SUM(CONVERT(FLOAT, M6)) AS M6, SUM(CONVERT(FLOAT, M7)) AS M7, SUM(CONVERT(FLOAT, M8)) AS M8, SUM(CONVERT(FLOAT, M9)) AS M9, SUM(CONVERT(FLOAT, M10)) AS M10, " +
                            " SUM(CONVERT(FLOAT, M11)) AS M11, SUM(CONVERT(FLOAT, M12)) AS M12 " +
                      "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                            " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" +
                            " GROUP BY YYYY, GUBUN ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sales_Target_Hap_Amount_GroupBy(string sArg_YYYY, string sArg_Flag, string sArg_Dept, string sArg_Month)
        {
            //=====
            string sqlText = "";

            //=====
            if (sArg_Month == "01")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "02")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "03")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "04")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "05")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "06")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "07")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "08")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7) + CONVERT(FLOAT, M8)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "09")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7) + CONVERT(FLOAT, M8) + CONVERT(FLOAT, M9)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "10")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7) + CONVERT(FLOAT, M8) + CONVERT(FLOAT, M9) + CONVERT(FLOAT, M10) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "11")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7) + CONVERT(FLOAT, M8) + CONVERT(FLOAT, M9) + CONVERT(FLOAT, M10) + " +
                                "     CONVERT(FLOAT, M11)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            if (sArg_Month == "12")
            {
                sqlText = "SELECT YYYY, GUBUN, " +
                                " SUM(CONVERT(FLOAT, M1) + CONVERT(FLOAT, M2) + CONVERT(FLOAT, M3) + CONVERT(FLOAT, M4) + CONVERT(FLOAT, M5) + " +
                                "     CONVERT(FLOAT, M6) + CONVERT(FLOAT, M7) + CONVERT(FLOAT, M8) + CONVERT(FLOAT, M9) + CONVERT(FLOAT, M10) + " +
                                "     CONVERT(FLOAT, M11) + CONVERT(FLOAT, M12)) AS T_AMOUNT " +
                          "FROM F_OM_SALES_TARGET_AMOUNT WHERE " +
                                " YYYY = " + "'" + sArg_YYYY + "'" + " AND " + "GUBUN = " + "'" + sArg_Flag + "'" + " AND " + "DEPT IN (" + sArg_Dept + ")   " +
                          "GROUP BY YYYY, GUBUN ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }



    }



}
