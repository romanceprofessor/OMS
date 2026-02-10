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
    public class f_om_weekly_work_report
    {
        public static SqlDataReader get_Weekly_Work_Report(string sArg_Report_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_WEEKLY_WORK_REPORT WHERE REPORT_DATE = " + "'" + sArg_Report_Date + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Weekly_Work_Report_Next(string sArg_Report_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_WEEKLY_WORK_REPORT WHERE REPORT_DATE > " + "'" + sArg_Report_Date + "' ORDER BY REPORT_DATE ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Weekly_Work_Report_Prev(string sArg_Report_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_WEEKLY_WORK_REPORT WHERE REPORT_DATE < " + "'" + sArg_Report_Date + "' ORDER BY REPORT_DATE DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Weekly_Work_Report()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_WEEKLY_WORK_REPORT ORDER BY REPORT_DATE DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Weekly_Work_Report(string sArg_Report_Date, string sArg_Dept1_Name, string sArg_Dept1_Report, string sArg_Dept1_Plan, 
                                                     string sArg_Dept2_Name, string sArg_Dept2_Report, string sArg_Dept2_Plan, string sArg_Dept3_Name, string sArg_Dept3_Report, string sArg_Dept3_Plan, 
                                                     string sArg_Dept4_Name, string sArg_Dept4_Report, string sArg_Dept4_Plan, string sArg_Dept5_Name, string sArg_Dept5_Report, string sArg_Dept5_Plan, 
                                                     string sArg_Dept6_Name, string sArg_Dept6_Report, string sArg_Dept6_Plan, string sArg_Car, string sArg_Liq, string sArg_FMOLS)
        {
            //=====
            string sqlText = null;

            //=====
            sArg_Dept1_Report = sArg_Dept1_Report.Replace("'", "`");
            sArg_Dept1_Plan = sArg_Dept1_Plan.Replace("'", "`");

            sArg_Dept2_Report = sArg_Dept2_Report.Replace("'", "`");
            sArg_Dept2_Plan = sArg_Dept2_Plan.Replace("'", "`");

            sArg_Dept3_Report = sArg_Dept3_Report.Replace("'", "`");
            sArg_Dept3_Plan = sArg_Dept3_Plan.Replace("'", "`");

            sArg_Dept4_Report = sArg_Dept4_Report.Replace("'", "`");
            sArg_Dept4_Plan = sArg_Dept4_Plan.Replace("'", "`");

            sArg_Dept5_Report = sArg_Dept5_Report.Replace("'", "`");
            sArg_Dept5_Plan = sArg_Dept5_Plan.Replace("'", "`");

            sArg_Dept6_Report = sArg_Dept6_Report.Replace("'", "`");
            sArg_Dept6_Plan = sArg_Dept6_Plan.Replace("'", "`");

            sArg_Car = sArg_Car.Replace("'", "`");
            sArg_Liq = sArg_Liq.Replace("'", "`");
            sArg_FMOLS = sArg_FMOLS.Replace("'", "`");

            //=====
            sqlText = "INSERT INTO F_OM_WEEKLY_WORK_REPORT ( REPORT_DATE, DEPT_1_NAME, DEPT_1_REPORT, DEPT_1_PLAN, DEPT_2_NAME, DEPT_2_REPORT, DEPT_2_PLAN, DEPT_3_NAME, DEPT_3_REPORT, DEPT_3_PLAN, " +
                                                           " DEPT_4_NAME, DEPT_4_REPORT, DEPT_4_PLAN, DEPT_5_NAME, DEPT_5_REPORT, DEPT_5_PLAN, DEPT_6_NAME, DEPT_6_REPORT, DEPT_6_PLAN, " +
                                                           " CAR_SALES, LIQ_SALES, FMOLS_SALES, W_ID, W_DATE ) VALUES ( " +
                        "'" + sArg_Report_Date + "'" + " , " +
                        "'" + sArg_Dept1_Name + "'" + " , " +
                        "'" + sArg_Dept1_Report + "'" + " , " +
                        "'" + sArg_Dept1_Plan + "'" + " , " +
                        "'" + sArg_Dept2_Name + "'" + " , " +
                        "'" + sArg_Dept2_Report + "'" + " , " +
                        "'" + sArg_Dept2_Plan + "'" + " , " +
                        "'" + sArg_Dept3_Name + "'" + " , " +
                        "'" + sArg_Dept3_Report + "'" + " , " +
                        "'" + sArg_Dept3_Plan + "'" + " , " +
                        "'" + sArg_Dept4_Name + "'" + " , " +
                        "'" + sArg_Dept4_Report + "'" + " , " +
                        "'" + sArg_Dept4_Plan + "'" + " , " +
                        "'" + sArg_Dept5_Name + "'" + " , " +
                        "'" + sArg_Dept5_Report + "'" + " , " +
                        "'" + sArg_Dept5_Plan + "'" + " , " +
                        "'" + sArg_Dept6_Name + "'" + " , " +
                        "'" + sArg_Dept6_Report + "'" + " , " +
                        "'" + sArg_Dept6_Plan + "'" + " , " +
                        "'" + sArg_Car + "'" + " , " +
                        "'" + sArg_Liq + "'" + " , " +
                        "'" + sArg_FMOLS + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Weekly_Work_Report_Date_Create(string sArg_Report_Date)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_WEEKLY_WORK_REPORT ( REPORT_DATE, W_ID, W_DATE ) VALUES ( " +
                        "'" + sArg_Report_Date + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Weekly_Work_Report(string sArg_Report_Date, string sArg_Dept1_Name, string sArg_Dept1_Report, string sArg_Dept1_Plan, 
                                                       string sArg_Dept2_Name, string sArg_Dept2_Report, string sArg_Dept2_Plan, string sArg_Dept3_Name, string sArg_Dept3_Report, string sArg_Dept3_Plan,
                                                       string sArg_Dept4_Name, string sArg_Dept4_Report, string sArg_Dept4_Plan, string sArg_Dept5_Name, string sArg_Dept5_Report, string sArg_Dept5_Plan,
                                                       string sArg_Dept6_Name, string sArg_Dept6_Report, string sArg_Dept6_Plan, string sArg_Car, string sArg_Liq, string sArg_FMOLS)
        {
            //=====
            string sqlText;

            //=====
            sArg_Dept1_Report = sArg_Dept1_Report.Replace("'", "`");
            sArg_Dept1_Plan = sArg_Dept1_Plan.Replace("'", "`");

            sArg_Dept2_Report = sArg_Dept2_Report.Replace("'", "`");
            sArg_Dept2_Plan = sArg_Dept2_Plan.Replace("'", "`");

            sArg_Dept3_Report = sArg_Dept3_Report.Replace("'", "`");
            sArg_Dept3_Plan = sArg_Dept3_Plan.Replace("'", "`");

            sArg_Dept4_Report = sArg_Dept4_Report.Replace("'", "`");
            sArg_Dept4_Plan = sArg_Dept4_Plan.Replace("'", "`");

            sArg_Dept5_Report = sArg_Dept5_Report.Replace("'", "`");
            sArg_Dept5_Plan = sArg_Dept5_Plan.Replace("'", "`");

            sArg_Dept6_Report = sArg_Dept6_Report.Replace("'", "`");
            sArg_Dept6_Plan = sArg_Dept6_Plan.Replace("'", "`");

            sArg_Car = sArg_Car.Replace("'", "`");
            sArg_Liq = sArg_Liq.Replace("'", "`");
            sArg_FMOLS = sArg_FMOLS.Replace("'", "`");

            //=====   
            sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_1_NAME   = " + "'" + sArg_Dept1_Name + "'" + " , " +
                                " DEPT_1_REPORT = " + "'" + sArg_Dept1_Report + "'" + " , " +
                                " DEPT_1_PLAN   = " + "'" + sArg_Dept1_Plan + "'" + " , " +
                                " DEPT_2_NAME   = " + "'" + sArg_Dept2_Name + "'" + " , " +
                                " DEPT_2_REPORT = " + "'" + sArg_Dept2_Report + "'" + " , " +
                                " DEPT_2_PLAN   = " + "'" + sArg_Dept2_Plan + "'" + " , " +
                                " DEPT_3_NAME   = " + "'" + sArg_Dept3_Name + "'" + " , " +
                                " DEPT_3_REPORT = " + "'" + sArg_Dept3_Report + "'" + " , " +
                                " DEPT_3_PLAN   = " + "'" + sArg_Dept3_Plan + "'" + " , " +
                                " DEPT_4_NAME   = " + "'" + sArg_Dept4_Name + "'" + " , " +
                                " DEPT_4_REPORT = " + "'" + sArg_Dept4_Report + "'" + " , " +
                                " DEPT_4_PLAN   = " + "'" + sArg_Dept4_Plan + "'" + " , " +
                                " DEPT_5_NAME   = " + "'" + sArg_Dept5_Name + "'" + " , " +
                                " DEPT_5_REPORT = " + "'" + sArg_Dept5_Report + "'" + " , " +
                                " DEPT_5_PLAN   = " + "'" + sArg_Dept5_Plan + "'" + " , " +
                                " DEPT_6_NAME   = " + "'" + sArg_Dept6_Name + "'" + " , " +
                                " DEPT_6_REPORT = " + "'" + sArg_Dept6_Report + "'" + " , " +
                                " DEPT_6_PLAN   = " + "'" + sArg_Dept6_Plan + "'" + " , " +
                                " CAR_SALES     = " + "'" + sArg_Car + "'" + " , " +
                                " LIQ_SALES     = " + "'" + sArg_Liq + "'" + " , " +
                                " FMOLS_SALES   = " + "'" + sArg_FMOLS + "'" + " , " +     
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Weekly_Work_Report_1(string sArg_Report_Date, string sArg_Dept_Name, string sArg_Dept_Report, string sArg_Dept_Plan)
        {
            //=====
            string sqlText = "";

            //=====
            sArg_Dept_Report = sArg_Dept_Report.Replace("'", "`");
            sArg_Dept_Plan = sArg_Dept_Plan.Replace("'", "`");

            //=====   
            if (sArg_Dept_Name == "영업팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_1_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_1_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_1_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "해외영업팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_2_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_2_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_2_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "베트남 지사")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_3_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_3_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_3_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "관세팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_4_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_4_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_4_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "업무팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_5_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_5_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_5_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "전산팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_6_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_6_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_6_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }
       
        public static string update_Weekly_Work_Report_File(string sArg_Report_Date, string sArg_Dept_Name, string sArg_Upload_DIR, string sArg_New_File_Name1, string sArg_New_File_Name2, string sArg_New_File_Name3)
        {
            //=====
            string sqlText = "";
         
            //=====   
            if (sArg_Dept_Name == "영업팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET ";
                sqlText = sqlText + " FILE_DIR   = " + "'" + sArg_Upload_DIR + "'" + " , ";
                if (sArg_New_File_Name1 != "")
                    sqlText = sqlText + " DEPT_1_F_NAME1 = " + "'" + sArg_New_File_Name1 + "'" + " , ";
                if (sArg_New_File_Name2 != "")
                    sqlText = sqlText + " DEPT_1_F_NAME2 = " + "'" + sArg_New_File_Name2 + "'" + " , ";
                if (sArg_New_File_Name3 != "")
                    sqlText = sqlText + " DEPT_1_F_NAME3 = " + "'" + sArg_New_File_Name3 + "'" + " , ";
                sqlText = sqlText + " W_ID          = " + "'" + Common.comVarUserID + "'" + " , ";
                sqlText = sqlText + " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   ";
                sqlText = sqlText + " WHERE        ";
                sqlText = sqlText + " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_Dept_Name == "해외영업팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET ";
                sqlText = sqlText + " FILE_DIR   = " + "'" + sArg_Upload_DIR + "'" + " , ";
                if (sArg_New_File_Name1 != "")
                    sqlText = sqlText + " DEPT_2_F_NAME1 = " + "'" + sArg_New_File_Name1 + "'" + " , ";
                if (sArg_New_File_Name2 != "")
                    sqlText = sqlText + " DEPT_2_F_NAME2 = " + "'" + sArg_New_File_Name2 + "'" + " , ";
                if (sArg_New_File_Name3 != "")
                    sqlText = sqlText + " DEPT_2_F_NAME3 = " + "'" + sArg_New_File_Name3 + "'" + " , ";
                sqlText = sqlText + " W_ID          = " + "'" + Common.comVarUserID + "'" + " , ";
                sqlText = sqlText + " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   ";
                sqlText = sqlText + " WHERE        ";
                sqlText = sqlText + " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Weekly_Work_Report_File_Del(string sArg_Report_Date, string sArg_File_Gubun)
        {
            //=====
            string sqlText = "";

            //=====   
            if (sArg_File_Gubun == "File_1_1")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +                              
                                " DEPT_1_F_NAME1 = " + "''" + "  " +                               
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_File_Gubun == "File_1_2")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_1_F_NAME2 = " + "''" + "  " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_File_Gubun == "File_1_3")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_1_F_NAME3 = " + "''" + "  " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_File_Gubun == "File_2_1")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_2_F_NAME1 = " + "''" + "  " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_File_Gubun == "File_2_2")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_2_F_NAME2 = " + "''" + "  " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            if (sArg_File_Gubun == "File_2_3")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_2_F_NAME3 = " + "''" + "  " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

         


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Weekly_Work_Report_Sales(string sArg_Report_Date, string sArg_Dept_Name, string sArg_Dept_Report, string sArg_Dept_Plan, string sArg_Car, string sArg_FMOLS)
        {
            //=====
            string sqlText = "";

            //=====
            sArg_Dept_Report = sArg_Dept_Report.Replace("'", "`");
            sArg_Dept_Plan = sArg_Dept_Plan.Replace("'", "`");

            //=====   
            if (sArg_Dept_Name == "영업팀")
            {
                sqlText = "UPDATE F_OM_WEEKLY_WORK_REPORT SET " +
                                " DEPT_1_NAME   = " + "'" + sArg_Dept_Name + "'" + " , " +
                                " DEPT_1_REPORT = " + "'" + sArg_Dept_Report + "'" + " , " +
                                " DEPT_1_PLAN   = " + "'" + sArg_Dept_Plan + "'" + " , " +
                                " CAR_SALES     = " + "'" + sArg_Car + "'" + " , " +                                
                                " FMOLS_SALES   = " + "'" + sArg_FMOLS + "'" + " , " +     
                                " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                                " W_DATE        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                " WHERE        " +
                                " REPORT_DATE   = " + "'" + sArg_Report_Date + "'";
            }

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Weekly_Work_Report(string sArg_Report_Date)
        {
            //=====
            string sqlText;

            //=====   
            sqlText = "DELETE FROM F_OM_WEEKLY_WORK_REPORT WHERE REPORT_DATE = " + "'" + sArg_Report_Date + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
    }
}
