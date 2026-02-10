using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;

namespace OMS.SQL
{
    public class f_sl_cop_car_main
    {
        public static SqlDataReader get_Cop_Car()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR WHERE CAR_SCH = 'Y'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car(string sArg_Date1, string sArg_Date2, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN WHERE OP_DATE BETWEEN " + "'" + sArg_Date1 + "'" + " AND " + "'" + sArg_Date2 + "'" + " AND CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Main(DateTime dArg_Date1, DateTime dArg_Date2)
        {
            //=====
            string sqlText = null;
            string sStart_Date = "", sEnd_Date = "";

            sStart_Date = dArg_Date1.ToString().Trim().Replace("-", "").Substring(0, 8);
            sEnd_Date = dArg_Date2.ToString().Trim().Replace("-", "").Substring(0, 8);
            
            //=====
            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN WHERE OP_DATE BETWEEN '" + sStart_Date + "' and '" + sEnd_Date + "'" +" ORDER BY CAR_REG_NO ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Day(DateTime dArg_Date1)
        {
            //=====
            string sqlText = null;
            string sStart_Date = "";

            sStart_Date = dArg_Date1.ToString().Trim().Replace("-", "").Substring(0, 8);
            
            //=====
            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN where OP_DATE = '" + sStart_Date + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader save_Cop_Car_Main(string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_COP_CAR_ARR_MAIN ( OP_DATE, CAR_REG_NO ) " + 
                     " VALUES ( " + 
                     "'" + sArg_OP_Date    + "'" + ", " + 
                     "'" + sArg_Car_Reg_No + "'" + 
                     ")" ;

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string update_Cop_Car_Main(string sArg_OP_Date, string sArg_Car_Reg_No, string sArg_OP_Id, string sArg_OP_Name,  string sArg_Dest, string sArg_W_ID, string sArg_W_DT)
        {
            //=====
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR_ARR_MAIN SET " +
                    " OP_ID "             + " = " + "'" + sArg_OP_Id + "'" + ", " +
                    " OP_NAME "           + " = " + "'" + sArg_OP_Name + "'" + ", " +
                    " DEST "              + " = " + "'" + sArg_Dest + "'" + ", " +
                    " W_ID "              + " = " + "'" + sArg_W_ID + "'" + ", " +
                    " W_DT "              + " = " + "'" + sArg_W_DT + "'" +
                    " WHERE " +
                    " OP_DATE "           + " = " + "'" + sArg_OP_Date + "'" + " AND " +
                    " CAR_REG_NO "        + " = " + "'" + sArg_Car_Reg_No + "'";



            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }

        public static string delete_Cop_Car_Main(string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;
            string sStart_Date = "";

            //=====
            sqlText = "DELETE FROM F_SL_COP_CAR_ARR_MAIN WHERE "+
                                                       " CAR_REG_NO = '" + sArg_Car_Reg_No + "'" + " AND " + 
                                                       " ( OP_ID   ='' OR OP_ID IS NULL ) " + " AND " +
                                                       " ( OP_NAME ='' OR OP_NAME IS NULL ) " + " AND " +
                                                       " ( DEST    ='' OR DEST IS NULL ) " + " AND " +
                                                       " ( W_ID    ='' OR W_ID IS NULL ) " + " AND " +
                                                       " ( W_DT  ='' OR W_DT IS NULL ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    
    }
}
