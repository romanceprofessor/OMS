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
    class f_om_farm_main_1
    {
        //=====
        public static SqlDataReader get_Farm_Main_1()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_MAIN_1 ORDER BY CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Farm_Main_4()
        {
            //=====
            DataTable dt = new DataTable();

            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_MAIN_1 ORDER BY CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt.Clear();
            dt.Load(dr);

            return dt;
        }


        public static SqlDataReader get_Farm_Main_1(string sArg_CustID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_MAIN_1 WHERE CUST_ID = " + "'" + sArg_CustID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Farm_Main_2(string sArg_SalesID)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_MAIN_1 WHERE SALES_ID = " + "'" + sArg_SalesID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Farm_Main_3(string sArg_Meeting_Date_1, string sArg_Meeting_Date_2)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT * FROM F_OM_FARM_MAIN_1 WHERE " +
                                "CUST_ID IN (SELECT CUST_ID FROM F_OM_FARM_SUB_1 WHERE M_DATE >= " + "'" + sArg_Meeting_Date_1 + "'" + " AND " +
                                "                                                      M_DATE <= " + "'" + sArg_Meeting_Date_2 + "'" + " ) ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static SqlDataReader get_Farm_Main_CUST_Group()
        {
            //=====
            string sqlText;

            //=====
            sqlText = "SELECT CUST_ID, CUST_NAME FROM F_OM_FARM_MAIN_1 ORDER BY CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static string save_Farm_Main_1(string sArg_CUST_ID,        string sArg_CUST_NAME,      string sArg_SALES_ID,  string sArg_SALES_NAME,     string sArg_CS_PIC,    string sArg_CS_NAME,
                                              string sArg_Exist_OO,       string sArg_Exist_OO_AREA,  string sArg_Exist_OI,  string sArg_Exist_OI_AREA,  string sArg_Exist_AO,  string sArg_Exist_AO_AREA,  string sArg_Exist_AI,  string sArg_Exist_AI_AREA,
                                              string sArg_Enable_OO,      string sArg_Enable_OO_AREA, string sArg_Enable_OI, string sArg_Enable_OI_AREA, string sArg_Enable_AO, string sArg_Enable_AO_AREA, string sArg_Enable_AI, string sArg_Enable_AI_AREA,
                                              string sArg_Farm_OO,        string sArg_Farm_OO_AREA,   string sArg_Farm_OI,   string sArg_Farm_OI_AREA,   string sArg_Farm_AO,   string sArg_Farm_AO_AREA,   string sArg_Farm_AI,   string sArg_Farm_AI_AREA,
                                              string sArg_PROCESS_STATUS, string sArg_FARM_F_REASON)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "INSERT INTO F_OM_FARM_MAIN_1 ( CUST_ID,        CUST_NAME,      SALES_ID,    SALES_NAME,     CS_ID,     CS_NAME, " +
                                                   "  EXIST_OO,       EXIST_OO_AREA,  EXIST_OI,    EXIST_OI_AREA,  EXIST_AO,  EXIST_AO_AREA,  EXIST_AI,  EXIST_AI_AREA, " +
                                                   "  ENABLE_OO,      ENABLE_OO_AREA, ENABLE_OI,   ENABLE_OI_AREA, ENABLE_AO, ENABLE_AO_AREA, ENABLE_AI, ENABLE_AI_AREA, " +
                                                   "  FARM_OO,        FARM_OO_AREA,   FARM_OI,     FARM_OI_AREA,   FARM_AO,   FARM_AO_AREA,   FARM_AI,   FARM_AI_AREA, " +
                                                   "  PROCESS_STATUS, FARM_F_REASON,  W_ID,        W_DT " +
                                " ) VALUES ( " +
                        "'" + sArg_CUST_ID + "'" + " , " +
                        "'" + sArg_CUST_NAME + "'" + " , " +
                        "'" + sArg_SALES_ID + "'" + " , " +
                        "'" + sArg_SALES_NAME + "'" + " , " +
                        "'" + sArg_CS_PIC + "'" + " , " +
                        "'" + sArg_CS_NAME + "'" + " , " +

                        "'" + sArg_Exist_OO + "'" + " , " +
                        "'" + sArg_Exist_OO_AREA + "'" + " , " +
                        "'" + sArg_Exist_OI + "'" + " , " +
                        "'" + sArg_Exist_OI_AREA + "'" + " , " +
                        "'" + sArg_Exist_AO + "'" + " , " +
                        "'" + sArg_Exist_AO_AREA + "'" + " , " +
                        "'" + sArg_Exist_AI + "'" + " , " +
                        "'" + sArg_Exist_AI_AREA + "'" + " , " +

                        "'" + sArg_Enable_OO + "'" + " , " +
                        "'" + sArg_Enable_OO_AREA + "'" + " , " +
                        "'" + sArg_Enable_OI + "'" + " , " +
                        "'" + sArg_Enable_OI_AREA + "'" + " , " +
                        "'" + sArg_Enable_AO + "'" + " , " +
                        "'" + sArg_Enable_AO_AREA + "'" + " , " +
                        "'" + sArg_Enable_AI + "'" + " , " +
                        "'" + sArg_Enable_AI_AREA + "'" + " , " +

                        "'" + sArg_Farm_OO + "'" + " , " +
                        "'" + sArg_Farm_OO_AREA + "'" + " , " +
                        "'" + sArg_Farm_OI + "'" + " , " +
                        "'" + sArg_Farm_OI_AREA + "'" + " , " +
                        "'" + sArg_Farm_AO + "'" + " , " +
                        "'" + sArg_Farm_AO_AREA + "'" + " , " +
                        "'" + sArg_Farm_AI + "'" + " , " +
                        "'" + sArg_Farm_AI_AREA + "'" + " , " +

                        "'" + sArg_PROCESS_STATUS + "'" + " , " +
                        "'" + sArg_FARM_F_REASON + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "   " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_Farm_Main_1(string sArg_CUST_ID,        string sArg_CUST_NAME,      string sArg_SALES_ID,  string sArg_SALES_NAME,     string sArg_CS_PIC,    string sArg_CS_NAME,
                                                string sArg_Exist_OO,       string sArg_Exist_OO_AREA,  string sArg_Exist_OI,  string sArg_Exist_OI_AREA,  string sArg_Exist_AO,  string sArg_Exist_AO_AREA,  string sArg_Exist_AI,  string sArg_Exist_AI_AREA,
                                                string sArg_Enable_OO,      string sArg_Enable_OO_AREA, string sArg_Enable_OI, string sArg_Enable_OI_AREA, string sArg_Enable_AO, string sArg_Enable_AO_AREA, string sArg_Enable_AI, string sArg_Enable_AI_AREA,
                                                string sArg_Farm_OO,        string sArg_Farm_OO_AREA,   string sArg_Farm_OI,   string sArg_Farm_OI_AREA,   string sArg_Farm_AO,   string sArg_Farm_AO_AREA,   string sArg_Farm_AI,   string sArg_Farm_AI_AREA,        
                                                string sArg_PROCESS_STATUS, string sArg_FARM_F_REASON)
        {
            //=====
            string sqlText, sProcess_Status;

            //=====
            sProcess_Status = sArg_PROCESS_STATUS;

            if (sArg_FARM_F_REASON != "") sProcess_Status = "5. Farming Close";

            //=====
            sqlText = "UPDATE F_OM_FARM_MAIN_1 SET CUST_NAME      = " + "'" + sArg_CUST_NAME + "'" + " , " +
                                                 " SALES_ID       = " + "'" + sArg_SALES_ID + "'" + " , " +
                                                 " SALES_NAME     = " + "'" + sArg_SALES_NAME + "'" + " , " +
                                                 " CS_ID          = " + "'" + sArg_CS_PIC + "'" + " , " +
                                                 " CS_NAME        = " + "'" + sArg_CS_NAME + "'" + " , " +

                                                 " EXIST_OO       = " + "'" + sArg_Exist_OO + "'" + " , " +
                                                 " EXIST_OO_AREA  = " + "'" + sArg_Exist_OO_AREA + "'" + " , " +
                                                 " EXIST_OI       = " + "'" + sArg_Exist_OI + "'" + " , " +
                                                 " EXIST_OI_AREA  = " + "'" + sArg_Exist_OI_AREA + "'" + " , " +
                                                 " EXIST_AO       = " + "'" + sArg_Exist_AO + "'" + " , " +
                                                 " EXIST_AO_AREA  = " + "'" + sArg_Exist_AO_AREA + "'" + " , " +
                                                 " EXIST_AI       = " + "'" + sArg_Exist_AI + "'" + " , " +
                                                 " EXIST_AI_AREA  = " + "'" + sArg_Exist_AI_AREA + "'" + " , " +

                                                 " ENABLE_OO      = " + "'" + sArg_Enable_OO + "'" + " , " +
                                                 " ENABLE_OO_AREA = " + "'" + sArg_Enable_OO_AREA + "'" + " , " +
                                                 " ENABLE_OI      = " + "'" + sArg_Enable_OI + "'" + " , " +
                                                 " ENABLE_OI_AREA = " + "'" + sArg_Enable_OI_AREA + "'" + " , " +
                                                 " ENABLE_AO      = " + "'" + sArg_Enable_AO + "'" + " , " +
                                                 " ENABLE_AO_AREA = " + "'" + sArg_Enable_AO_AREA + "'" + " , " +
                                                 " ENABLE_AI      = " + "'" + sArg_Enable_AI + "'" + " , " +
                                                 " ENABLE_AI_AREA = " + "'" + sArg_Enable_AI_AREA + "'" + " , " +

                                                 " FARM_OO       = " + "'" + sArg_Farm_OO + "'" + " , " +
                                                 " FARM_OO_AREA  = " + "'" + sArg_Farm_OO_AREA + "'" + " , " +
                                                 " FARM_OI       = " + "'" + sArg_Farm_OI + "'" + " , " +
                                                 " FARM_OI_AREA  = " + "'" + sArg_Farm_OI_AREA + "'" + " , " +
                                                 " FARM_AO       = " + "'" + sArg_Farm_AO + "'" + " , " +
                                                 " FARM_AO_AREA  = " + "'" + sArg_Farm_AO_AREA + "'" + " , " +
                                                 " FARM_AI       = " + "'" + sArg_Farm_AI + "'" + " , " +
                                                 " FARM_AI_AREA  = " + "'" + sArg_Farm_AI_AREA + "'" + " , " +

                                                 " PROCESS_STATUS = " + "'" + sProcess_Status + "'" + " , " +
                                                 " FARM_F_REASON  = " + "'" + sArg_FARM_F_REASON + "'" + " , " +
                                                 " W_ID           = " + "'" + Common.comVarUserID + "'" + " , " +
                                                 " W_DT           = " + "'" + Common.comVarUserDate + "'" + "   " +
                                                 " WHERE " +
                                                 " CUST_ID        = " + "'" + sArg_CUST_ID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Farm_Main_1(string sArg_CUST_ID)
        {
            //=====
            string sqlText;

            sqlText = "DELETE FROM F_OM_FARM_MAIN_1 WHERE CUST_ID = " + "'" + sArg_CUST_ID + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }
    }
}
