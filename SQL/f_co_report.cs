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

    class f_co_report
    {
        public static string ReportSave(string sReportCode,string sType, string sUserID,string sName,string sDept,string sPosition,string sStartDate,string sEndDate,string sNote ,string sDate,
                                        string sTrip,string sCompanion,string sLocation,string sCustName,string sCost,string sSubject,string sReportSort)
        {
            string sqlText = "INSERT INTO f_co_report (sReportCode, sType, sUserID, sName, sDept, sPosition, sStartDate, sEndDate, sNote , sDate,sTrip,sCompanion, sLocation,sCustName,sCost,sSubject,sReportSort)  VALUES ( " +
                         "'" + sReportCode + "'" + " , " +
                         "'" + sType       + "'" + " , " +
                         "'" + sUserID     + "'" + " , " +
                         "'" + sName       + "'" + " , " +
                         "'" + sDept       + "'" + " , " +
                         "'" + sPosition   + "'" + " , " +
                         "'" + sStartDate  + "'" + " , " +
                         "'" + sEndDate    + "'" + " , " +
                         "'" + sNote       + "'" + " , " +
                         "'" + sDate       + "'" + " , " +
                         "'" + sTrip       + "'" + " , " +
                         "'" + sCompanion  + "'" + " , " +
                         "'" + sLocation   + "'" + " , " +
                         "'" + sCustName   + "'" + " , " +
                         "'" + sCost       + "'" + " , " +
                         "'" + sSubject    + "'" + " , " +
                         "'" + sReportSort + "'" + " ) ";
                         

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportSave(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sNote, string sDate, string sArg_total,
                                        string sLocation, string sCustName, string sSubject, string sReportSort)
        {
            string sqlText = "INSERT INTO f_co_report (sReportCode, sType, sUserID, sName, sDept, sPosition, sNote , sDate, sTotal, sLocation, sCustName, sSubject, sReportSort)  VALUES ( " +
                         "'" + sReportCode + "'" + " , " +
                         "'" + sType       + "'" + " , " +
                         "'" + sUserID     + "'" + " , " +
                         "'" + sName       + "'" + " , " +
                         "'" + sDept       + "'" + " , " +
                         "'" + sPosition   + "'" + " , " +
                         "'" + sNote       + "'" + " , " +
                         "'" + sDate       + "'" + " , " +
                         "'" + sArg_total  + "'" + " , " +
                         "'" + sLocation   + "'" + " , " +
                         "'" + sCustName   + "'" + " , " +
                         "'" + sSubject    + "'" + " , " +
                         "'" + sReportSort + "'" + " ) ";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportUpdate(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sNote, string sDate, string sTotal,
                                          string sLocation, string sCustName, string sSubject, string sReportSort)
        {
            string sqlText = "UPDATE f_co_report SET   " +
                         "sReportCode='" + sReportCode   + "'" + " , " +
                         "sType='"       + sType         + "'" + " , " +
                         "sUserID='"     + sUserID       + "'" + " , " +
                         "sName='"       + sName         + "'" + " , " +
                         "sDept='"       + sDept         + "'" + " , " +
                         "sPosition='"   + sPosition     + "'" + " , " +
                         "sNote='"       + sNote         + "'" + " , " +
                         "sDate='"       + sDate         + "'" + " , " +
                         "sTotal='"      + sTotal        + "'" + " , " +
                         "sLocation='"   + sLocation     + "'" + " , " +
                         "sCustName='"   + sCustName     + "'" + " , " +
                         "sSubject='"    + sSubject      + "'" + " , " +
                         "sReportSort='" + sReportSort   + "'" + "WHERE sReportCode = " + "'" + sReportCode + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportSave(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sStartDate, string sEndDate, string sNote,
                                        string sDate, string sCompanion, string sLocation, string sCustName, string sCost, string sSubject, string sReportSort)
        {
            string sqlText = "INSERT INTO f_co_report (sReportCode, sType, sUserID, sName, sDept, sPosition, sStartDate, sEndDate, sNote , sDate,sCompanion, sLocation,sCustName,sCost,sSubject,sReportSort)  VALUES ( " +
                         "'" + sReportCode + "'" + " , " +
                         "'" + sType       + "'" + " , " +
                         "'" + sUserID     + "'" + " , " +
                         "'" + sName       + "'" + " , " +
                         "'" + sDept       + "'" + " , " +
                         "'" + sPosition   + "'" + " , " +
                         "'" + sStartDate  + "'" + " , " +
                         "'" + sEndDate    + "'" + " , " +
                         "'" + sNote       + "'" + " , " +
                         "'" + sDate       + "'" + " , " +
                         "'" + sCompanion  + "'" + " , " +
                         "'" + sLocation   + "'" + " , " +
                         "'" + sCustName   + "'" + " , " +
                         "'" + sCost       + "'" + " , " +
                         "'" + sSubject    + "'" + " , " +
                         "'" + sReportSort + "'" + " ) ";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportSave_1(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sStartDate, string sEndDate, string sBankSTR,
                                          string sNote, string sDate, string sTrip, string sCompanion, string sLocation, string sCustName, string sExchange, string sTotal, string sSubject, string sReportSort)
        {
            string sqlText = "INSERT INTO f_co_report (sReportCode, sType, sUserID, sName, sDept, sPosition, sStartDate, sEndDate,sBankSTR, sNote , sDate,sTrip,sCompanion, sLocation,sCustName,sExchange,sTotal,sSubject,sReportSort)  VALUES ( " +
                         "'" + sReportCode + "'" + " , " +
                         "'" + sType       + "'" + " , " +
                         "'" + sUserID     + "'" + " , " +
                         "'" + sName       + "'" + " , " +
                         "'" + sDept       + "'" + " , " +
                         "'" + sPosition   + "'" + " , " +
                         "'" + sStartDate  + "'" + " , " +
                         "'" + sEndDate    + "'" + " , " +
                         "'" + sBankSTR    + "'" + " , " +
                         "'" + sNote       + "'" + " , " +
                         "'" + sDate       + "'" + " , " +
                         "'" + sTrip       + "'" + " , " +
                         "'" + sCompanion  + "'" + " , " +
                         "'" + sLocation   + "'" + " , " +
                         "'" + sCustName   + "'" + " , " +
                         "'" + sExchange   + "'" + " , " +
                         "'" + sTotal      + "'" + " , " +
                         "'" + sSubject    + "'" + " , " +
                         "'" + sReportSort + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }

        public static string ReportSave(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sBankSTR, string sNote, string sDate, string sSubject, string sReportSort, string sTotal)
        {
            string sqlText = "INSERT INTO f_co_report (sReportCode, sType, sUserID, sName, sDept, sPosition, sBankSTR, sNote , sDate,sSubject ,sTotal,sReportSort)  VALUES ( " +
                         "'" + sReportCode + "'" + " , " +
                         "'" + sType       + "'" + " , " +
                         "'" + sUserID     + "'" + " , " +
                         "'" + sName       + "'" + " , " +
                         "'" + sDept       + "'" + " , " +
                         "'" + sPosition   + "'" + " , " +
                         "'" + sBankSTR    + "'" + " , " +
                         "'" + sNote       + "'" + " , " +
                         "'" + sDate       + "'" + " , " +
                         "'" + sSubject    + "'" + " , " +
                         "'" + sTotal + "'" + " , " +
                         "'" + sReportSort + "'" + " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }

        public static string ReportUpdate(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sBankSTR, string sNote, string sDate, string sSubject,
                                          string sReportSort, string sArg_total)
        {
            string sqlText = "UPDATE f_co_report SET   " +
                         "sReportCode       = '" + sReportCode + "'" + " , " +
                         "sType             = '" + sType       + "'" + " , " +
                         "sUserID           = '" + sUserID     + "'" + " , " +
                         "sName             = '" + sName       + "'" + " , " +
                         "sDept             = '" + sDept       + "'" + " , " +
                         "sPosition         = '" + sPosition   + "'" + " , " +
                         "sBankSTR          = '" + sBankSTR    + "'" + " , " +
                         "sNote             = '" + sNote       + "'" + " , " +
                         "sDate             = '" + sDate       + "'" + " , " +
                         "sSubject          = '" + sSubject    + "'" + " , " +
                         "sReportSort       = '" + sReportSort + "'" + " , " +
                         "sTotal            = '" + sArg_total  + "'" + "  " +
                         "WHERE sReportCode = "  + "'" + sReportCode + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportUpdate_1(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sStartDate, string sEndDate, string sBankSTR, string sNote
                                          , string sDate, string sTrip, string sCompanion, string sLocation, string sCustName, string sExchange, string sTotal, string sSubject, string sReportSort)
        {
            string sqlText = "UPDATE f_co_report SET   " +
                         "sReportCode='" + sReportCode + "'" + " , " +
                         "sType='"       + sType       + "'" + " , " +
                         "sUserID='"     + sUserID     + "'" + " , " +
                         "sName='"       + sName       + "'" + " , " +
                         "sDept='"       + sDept       + "'" + " , " +
                         "sPosition='"   + sPosition   + "'" + " , " +
                         "sStartDate='"  + sStartDate  + "'" + " , " +
                         "sEndDate='"    + sEndDate    + "'" + " , " +
                         "sBankSTR='"    + sBankSTR    + "'" + " , " +
                         "sNote='"       + sNote       + "'" + " , " +
                         "sDate='"       + sDate       + "'" + " , " +
                         "sTrip='"       + sTrip       + "'" + " , " +
                         "sCompanion='"  + sCompanion  + "'" + " , " +
                         "sLocation='"   + sLocation   + "'" + " , " +
                         "sCustName='"   + sCustName   + "'" + " , " +
                         "sExchange='"   + sExchange   + "'" + " , " +
                         "sTotal='"      + sTotal      + "'" + " , " +
                         "sSubject='"    + sSubject    + "'" + " , " +
                         "sReportSort='" + sReportSort + "'" + "WHERE sReportCode = " + "'" + sReportCode + "'";
            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }
        public static string ReportUpdate(string sReportCode, string sType, string sUserID, string sName, string sDept, string sPosition, string sStartDate, string sEndDate, string sNote, string sDate,
                                          string sCompanion, string sLocation, string sCustName, string sCost, string sSubject, string sReportSort)
        {  
            string sqlText = "UPDATE f_co_report SET   " +
                         "sReportCode='" + sReportCode   + "'" + " , " +
                         "sType='"       + sType         + "'" + " , " +
                         "sUserID='"     + sUserID       + "'" + " , " +
                         "sName='"       + sName         + "'" + " , " +
                         "sDept='"       + sDept         + "'" + " , " +
                         "sPosition='"   + sPosition     + "'" + " , " +
                         "sStartDate='"  + sStartDate    + "'" + " , " +
                         "sEndDate='"    + sEndDate      + "'" + " , " +
                         "sNote='"       + sNote         + "'" + " , " +
                         "sDate='"       + sDate         + "'" + " , " +
                         "sCompanion='"  + sCompanion    + "'" + " , " +
                         "sLocation='"   + sLocation     + "'" + " , " +
                         "sCustName='"   + sCustName     + "'" + " , " +
                         "sCost='"       + sCost         + "'" + " , " +
                         "sSubject='"    + sSubject      + "'" + " , " +
                         "sReportSort='" + sReportSort + "'" + "WHERE sReportCode = " + "'" + sReportCode + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "CREATE";
        }

        public static SqlDataReader ReportSelect(string sUserID, string sType)
        {
            string sqlText = "SELECT  * FROM  f_co_report  WHERE ( " +
                        "sType='"    + sType   + "'" + " and " +
                        "sUserID ='" + sUserID + "'" + " ) " +
                        "ORDER BY sReportSort DESC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
            
        }
        public static SqlDataReader ReportSelect_Title(string sUserID, string sType, string sSearchText)
        {
            string sqlText = "SELECT  * FROM  f_co_report  WHERE ( " +
                        "sType='" + sType + "'" + " and " +
                        "sUserID ='" + sUserID + "'" + "and  " +
                        "sSubject LIKE '%" + sSearchText + "%'" + ") " +
                        "ORDER BY sReportSort DESC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }
        public static SqlDataReader ReportSelect_Text(string sUserID, string sType, string sSearchText)
        {
            string sqlText = "SELECT  * FROM  f_co_report  WHERE ( " +
                        "sType='" + sType + "'" + " and " +
                        "sUserID ='" + sUserID + "'" + "and  " +
                        "sNote LIKE '%" + sSearchText + "%'" + ") " +
                        "ORDER BY sReportSort DESC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }
        public static SqlDataReader ReportSelect(string sReportCode)
        {
            string sqlText = "SELECT  * FROM  f_co_report  WHERE ( " +
                        "sReportCode='" + sReportCode + "'" + " )" +
                        "ORDER BY sReportSort ASC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }
        public static string ReportDelete(string sReportCode)
        {
            string sqlText = "DELETE FROM  f_co_report  WHERE ( " +
                        "sReportCode='" + sReportCode + "'" + " )";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }
        public static SqlDataReader Get_Rest_CeoCheck(string sNotiCode)
         {
             string sqlText = "SELECT  * FROM  f_co_noti  WHERE ( " +
                         "sNotiCode='" + sNotiCode + "'" + " )";


             SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

             return dr;

         }

    }
}
