using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    public class f_om_dashboard
    {
        public static SqlDataReader get_Truck_Pickup(string sArg_CS_ID, string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;
            
            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE FM_CS_ID = '" + sArg_CS_ID + "' ";
            sqlText = sqlText + " AND (PICKUP_TM >= " + "'" + sArg_Date1 + "0000'" + " AND " + " PICKUP_TM <= " + "'" + sArg_Date2 + "2359'" + ") ";
            sqlText = sqlText + " AND TRUCK_PICKUP_MAIL_ORDER_TM <> '' ";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO ASC";
          
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }
        public static SqlDataReader get_Booking_Dashboard_Pickup(string sArg_CS_ID, string sArg_Sales_ID)
        {
            //=====
            string sqlText = null;

            //===== 
            sqlText = " SELECT B_REF_NO, SHIP_METHOD, SHIP_TYPE, CUST_NAME, TRUCK_NAME, TRUCK_PICKUP_MAIL_ORDER_TM, PICKUP_TM, TRUCK_PICKUP_ACTUAL_TM, TRUCK_ARRIVAL_ACTUAL_TM, FM_SALES_ID, FM_CS_ID ";
            sqlText = sqlText + " FROM F_OM_BOOKING ";
            sqlText = sqlText + " WHERE BOOKING_DT >= '20190801' ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND FM_SALES_ID = '" + sArg_Sales_ID + "' ";
            sqlText = sqlText + " AND TRUCK_ID <> 'SELTRU' ";
            sqlText = sqlText + " AND (TRUCK_PICKUP_MAIL_ORDER_TM = '' OR TRUCK_PICKUP_ACTUAL_TM = '' OR TRUCK_ARRIVAL_ACTUAL_TM = '' ";
            sqlText = sqlText + " OR TRUCK_PICKUP_MAIL_ORDER_TM IS NULL OR TRUCK_PICKUP_ACTUAL_TM IS NULL OR TRUCK_ARRIVAL_ACTUAL_TM IS NULL) ";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Dashboard_Pickup(string sArg_CS_ID, string sArg_Sales_ID, string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //===== 
            sqlText = " SELECT B_REF_NO, SHIP_METHOD, SHIP_TYPE, CUST_NAME, TRUCK_NAME, TRUCK_PICKUP_MAIL_ORDER_TM, PICKUP_TM, TRUCK_PICKUP_ACTUAL_TM, TRUCK_ARRIVAL_ACTUAL_TM, FM_SALES_ID, FM_CS_ID ";
            sqlText = sqlText + " FROM F_OM_BOOKING ";
            sqlText = sqlText + " WHERE BOOKING_DT >= '20190801' ";
            sqlText = sqlText + " AND (PICKUP_TM >= '" + sArg_Date1 + "0000' AND PICKUP_TM <= '" + sArg_Date2 + "2359') ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND FM_SALES_ID = '" + sArg_Sales_ID + "' ";
            sqlText = sqlText + " AND TRUCK_ID <> 'SELTRU' ";
            sqlText = sqlText + " AND (TRUCK_PICKUP_MAIL_ORDER_TM = '' OR TRUCK_PICKUP_ACTUAL_TM = '' OR TRUCK_ARRIVAL_ACTUAL_TM = '' ";
            sqlText = sqlText + " OR TRUCK_PICKUP_MAIL_ORDER_TM IS NULL OR TRUCK_PICKUP_ACTUAL_TM IS NULL OR TRUCK_ARRIVAL_ACTUAL_TM IS NULL) ";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

         
        public static SqlDataReader get_Booking_Dashboard_Doc(string sArg_CS_ID, string sArg_Sales_ID)
        {
            //=====
            string sqlText = null;            

            //===== 백오피스 파일 업로드 체크 안함
            sqlText = "  SELECT A.B_REF_NO, A.SHIP_METHOD, A.SHIP_TYPE, A.CUST_NAME, A.CIPL_DATE, A.DOCU_C_TM, A.POL_CODE, A.POD_CODE, A.FM_SALES_ID, A.FM_CS_ID,  ";
            sqlText = sqlText + " B.HBL_NO, A.FCL_LCL, A.DIRECT_BL, A.PORT_1_ETD AS ETD, A.PORT_1_ETA AS ETA,  ";
            sqlText = sqlText + " (CASE WHEN A.SHIP_TYPE = 'I' THEN 'Inbound' ELSE D.F_WDT END) AS SR_DATE,  E.SEND_DATE AS O_EDI_SEND, ";
            sqlText = sqlText + " F.SEND_DATE AS I_EDI_SEND,  G.SR_HOLD, G.SR_SEND, A.DOCU_C_TM AS SORT_DATE  ";
            sqlText = sqlText + " FROM F_OM_BOOKING A  LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_HOUSE C ON B.HBL_NO = C.HBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SO_SR D ON C.CONSOL_NO = D.CONSOL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_E_MANIFEST E ON C.MBL_NO = E.MBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_I_MANIFEST F ON C.MBL_NO = F.MBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_CO_BACKOFFICE_CHKLIST G ON A.B_REF_NO = G.B_REF_NO  ";
            sqlText = sqlText + " WHERE A.BOOKING_DT >= '201908010000'  ";           
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";
            sqlText = sqlText + " AND ";
            sqlText = sqlText + " ( " ;
            sqlText = sqlText + " (B.HBL_NO = '' OR B.HBL_NO IS NULL) ";
            sqlText = sqlText + " OR (A.SHIP_TYPE = 'O' AND (D.F_WDT = '' OR D.F_WDT IS NULL) AND (G.SR_SEND <> 'Y' OR G.SR_SEND IS NULL)) ";
            sqlText = sqlText + " OR G.SR_HOLD = 'Y' ";
            sqlText = sqlText + " OR (B.FCL_LCL = 'F' AND B.DIRECT_BL <> 'Y' AND (E.SEND_DATE = '' OR E.SEND_DATE IS NULL) AND (F.SEND_DATE = '' OR F.SEND_DATE IS NULL)) ";
            sqlText = sqlText + " ) ";
            sqlText = sqlText + " UNION ALL ";
            sqlText = sqlText + " SELECT A.B_REF_NO, A.SHIP_METHOD, A.SHIP_TYPE, A.CUST_NAME, A.CIPL_DATE, A.DOCU_C_TM, A.POL_CODE, A.POD_CODE, A.FM_SALES_ID, A.FM_CS_ID, "; 
            sqlText = sqlText + " B.HBL_NO, A.FCL_LCL, A.DIRECT_BL, A.PORT_1_ETD AS ETD,  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.PORT_3_ETA IS NOT NULL AND RTRIM(A.PORT_3_ETA) <> ''  THEN A.PORT_3_ETA  ";
            sqlText = sqlText + " WHEN A.PORT_2_ETA IS NOT NULL AND RTRIM(A.PORT_2_ETA) <> ''  THEN A.PORT_2_ETA  ";
            sqlText = sqlText + " ELSE A.PORT_1_ETA  ";
            sqlText = sqlText + " END) AS ETA,    ";
            sqlText = sqlText + " '' AS SR_DATE,  '' AS O_EDI_SEND, '' AS I_EDI_SEND,  '' AS SR_HOLD, '' AS SR_SEND, ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.SHIP_TYPE = 'O'  THEN A.PORT_1_ETD ";
            sqlText = sqlText + " ELSE  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.PORT_3_ETA IS NOT NULL AND RTRIM(A.PORT_3_ETA) <> ''  THEN A.PORT_3_ETA  ";
            sqlText = sqlText + " WHEN A.PORT_2_ETA IS NOT NULL AND RTRIM(A.PORT_2_ETA) <> ''  THEN A.PORT_2_ETA  ";
            sqlText = sqlText + " ELSE A.PORT_1_ETA  ";
            sqlText = sqlText + " END) ";
            sqlText = sqlText + " END) AS SORT_DATE ";
            sqlText = sqlText + " FROM F_OM_BOOKING A LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO   ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_HOUSE C ON B.HBL_NO = C.HBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_MASTER D ON B.MBL_NO = D.MBL_NO AND D.MBL_NO <> ''";
            sqlText = sqlText + " WHERE ((A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'O' AND A.BOOKING_DT >= '20190801') ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND A.PORT_3_ETA >= '20190801') ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND A.PORT_2_ETA >= '20190801') ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND A.PORT_1_ETA >= '20190801')) ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";
            sqlText = sqlText + " AND ((A.DIRECT_BL = 'Y' AND (D.BL_PRINT_ISSUE_DATE = '' OR D.BL_PRINT_ISSUE_DATE IS NULL)) ";
            sqlText = sqlText + " OR (A.DIRECT_BL <> 'Y' AND (C.BL_PRINT_ISSUE_DATE = '' OR C.BL_PRINT_ISSUE_DATE IS NULL)) ";
            sqlText = sqlText + " ) ";
            sqlText = sqlText + " ORDER BY SORT_DATE DESC, B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Dashboard_Doc(string sArg_CS_ID, string sArg_Sales_ID, string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;            

            //===== 백오피스 파일 업로드 체크 안함
            sqlText = "  SELECT A.B_REF_NO, A.SHIP_METHOD, A.SHIP_TYPE, A.CUST_NAME, A.CIPL_DATE, A.DOCU_C_TM, A.POL_CODE, A.POD_CODE, A.FM_SALES_ID, A.FM_CS_ID,  ";
            sqlText = sqlText + " B.HBL_NO, A.FCL_LCL, A.DIRECT_BL, A.PORT_1_ETD AS ETD, A.PORT_1_ETA AS ETA,  ";
            sqlText = sqlText + " (CASE WHEN A.SHIP_TYPE = 'I' THEN 'Inbound' ELSE D.F_WDT END) AS SR_DATE,  E.SEND_DATE AS O_EDI_SEND, ";
            sqlText = sqlText + " F.SEND_DATE AS I_EDI_SEND,  G.SR_HOLD, G.SR_SEND, A.DOCU_C_TM AS SORT_DATE  ";
            sqlText = sqlText + " FROM F_OM_BOOKING A  LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_HOUSE C ON B.HBL_NO = C.HBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SO_SR D ON C.CONSOL_NO = D.CONSOL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_E_MANIFEST E ON C.MBL_NO = E.MBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_I_MANIFEST F ON C.MBL_NO = F.MBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_CO_BACKOFFICE_CHKLIST G ON A.B_REF_NO = G.B_REF_NO  ";
            sqlText = sqlText + " WHERE A.BOOKING_DT >= '20190801'  ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";
            sqlText = sqlText + " AND (A.DOCU_C_TM >= '" + sArg_Date1 + "0000' AND A.DOCU_C_TM <= '" + sArg_Date2 + "2359') ";
            sqlText = sqlText + " AND ";
            sqlText = sqlText + " ( ";
            sqlText = sqlText + " (B.HBL_NO = '' OR B.HBL_NO IS NULL) ";
            sqlText = sqlText + " OR (A.SHIP_TYPE = 'O' AND (D.F_WDT = '' OR D.F_WDT IS NULL) AND (G.SR_SEND <> 'Y' OR G.SR_SEND IS NULL)) ";
            sqlText = sqlText + " OR G.SR_HOLD = 'Y' ";
            //sqlText = sqlText + " OR ( (E.SEND_DATE = '' OR E.SEND_DATE IS NULL) AND (F.SEND_DATE = '' OR F.SEND_DATE IS NULL)) ";
            sqlText = sqlText + " OR (1=1) ";
            sqlText = sqlText + " ) ";
            sqlText = sqlText + " UNION ALL ";
            sqlText = sqlText + " SELECT A.B_REF_NO, A.SHIP_METHOD, A.SHIP_TYPE, A.CUST_NAME, A.CIPL_DATE, A.DOCU_C_TM, A.POL_CODE, A.POD_CODE, A.FM_SALES_ID, A.FM_CS_ID,   ";
            sqlText = sqlText + " B.HBL_NO, A.FCL_LCL, A.DIRECT_BL, A.PORT_1_ETD AS ETD,  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.PORT_3_ETA IS NOT NULL AND RTRIM(A.PORT_3_ETA) <> ''  THEN A.PORT_3_ETA  ";
            sqlText = sqlText + " WHEN A.PORT_2_ETA IS NOT NULL AND RTRIM(A.PORT_2_ETA) <> ''  THEN A.PORT_2_ETA  ";
            sqlText = sqlText + " ELSE A.PORT_1_ETA  ";
            sqlText = sqlText + " END) AS ETA,    ";
            sqlText = sqlText + " '' AS SR_DATE,  '' AS O_EDI_SEND, '' AS I_EDI_SEND,  '' AS SR_HOLD, '' AS SR_SEND, ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.SHIP_TYPE = 'O'  THEN A.PORT_1_ETD ";
            sqlText = sqlText + " ELSE  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.PORT_3_ETA IS NOT NULL AND RTRIM(A.PORT_3_ETA) <> ''  THEN A.PORT_3_ETA  ";
            sqlText = sqlText + " WHEN A.PORT_2_ETA IS NOT NULL AND RTRIM(A.PORT_2_ETA) <> ''  THEN A.PORT_2_ETA  ";
            sqlText = sqlText + " ELSE A.PORT_1_ETA  ";
            sqlText = sqlText + " END) ";
            sqlText = sqlText + " END) AS SORT_DATE ";
            sqlText = sqlText + " FROM F_OM_BOOKING A LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO   ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_HOUSE C ON B.HBL_NO = C.HBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_MASTER D ON B.MBL_NO = D.MBL_NO AND D.MBL_NO <> '' ";
            sqlText = sqlText + " WHERE ";
            sqlText = sqlText + " A.BOOKING_DT >= '20190801' ";    
            sqlText = sqlText + " AND ((A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'O' AND (A.PORT_1_ETD >= '" + sArg_Date1 + "' AND A.PORT_1_ETD <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_3_ETA >= '" + sArg_Date1 + "' AND A.PORT_3_ETA <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_2_ETA >= '" + sArg_Date1 + "' AND A.PORT_2_ETA <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_1_ETA >= '" + sArg_Date1 + "' AND A.PORT_1_ETA <= '" + sArg_Date2 + "') )) ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";         
            sqlText = sqlText + " AND (((D.BL_PRINT_ISSUE_DATE = '' OR D.BL_PRINT_ISSUE_DATE IS NULL)) ";
            sqlText = sqlText + " OR ( (C.BL_PRINT_ISSUE_DATE = '' OR C.BL_PRINT_ISSUE_DATE IS NULL)) ";
            sqlText = sqlText + " ) ";
            sqlText = sqlText + " ORDER BY SORT_DATE DESC, B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }        

        public static SqlDataReader get_Booking_Dashboard_Account(string sArg_CS_ID, string sArg_Sales_ID)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT A.BOOKING_DT, A.B_REF_NO ,A.CUST_ID ,A.CUST_NAME, A.SHIP_METHOD, A.SHIP_TYPE, A.CIPL_DATE, A.PICKUP_TM, ";
            sqlText = sqlText + " A.TRUCK_NAME, A.TRUCK_PICKUP_MAIL_ORDER_TM, A.TRUCK_PICKUP_ACTUAL_TM, A.TRUCK_ARRIVAL_ACTUAL_TM, A.OMS_JOB_CLOSE, A.FM_SALES_ID, A.FM_CS_ID,";
            sqlText = sqlText + " B.HBL_NO, ";
            sqlText = sqlText + " C.ETD AS ETD, C.ETA AS ETA, C.BL_PRINT_ISSUE_DATE AS BL_PRINT_ISSUE_DATE, C.BL_PRINT_ISSUE_ID AS BL_PRINT_ISSUE_ID, C.BL_TYPE, C.BL_TYPE_1,";
            sqlText = sqlText + " D.S_CLOSE, ";
            sqlText = sqlText + " E.F_WDT AS SR_DATE, ";
            sqlText = sqlText + " F.SEND_DATE AS EDI_SEND, ";
            sqlText = sqlText + " G.HBL_NO AS INV_HBL_NO, ";
            sqlText = sqlText + " H.HBL_NO AS EXP_HBL_NO, ";
            sqlText = sqlText + " I.HBL_NO AS PTN_HBL_NO, ";
            sqlText = sqlText + " J.SHIPPING_ADVICE_PRINT_DATE AS SHIPPING_ADVICE_PRINT_DATE ";
            sqlText = sqlText + " FROM  ";
            sqlText = sqlText + " F_OM_BOOKING A  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_HOUSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_CLOSE D ON B.HBL_NO = D.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SO_SR E ON C.CONSOL_NO = E.CONSOL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_E_MANIFEST F ON C.MBL_NO = F.MBL_NO AND F.SEND_CHASU = '1'";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_INV_MAIN GROUP BY HBL_NO) G ON C.HBL_NO = G.HBL_NO  ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_EXPENSE GROUP BY HBL_NO) H ON C.HBL_NO = H.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_PTN_MAIN GROUP BY HBL_NO) I ON C.HBL_NO = I.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_MASTER J ON C.MBL_NO = J.MBL_NO AND J.MBL_NO <> ''  ";
            sqlText = sqlText + " WHERE  ";            
            sqlText = sqlText + " A.ship_method = 'S' ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' "; 
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";
            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " UNION ";
            sqlText = sqlText + " SELECT A.BOOKING_DT, A.B_REF_NO ,A.CUST_ID ,A.CUST_NAME, A.SHIP_METHOD, A.SHIP_TYPE, A.CIPL_DATE, A.PICKUP_TM, ";
            sqlText = sqlText + " A.TRUCK_NAME, A.TRUCK_PICKUP_MAIL_ORDER_TM, A.TRUCK_PICKUP_ACTUAL_TM, A.TRUCK_ARRIVAL_ACTUAL_TM, A.OMS_JOB_CLOSE, A.FM_SALES_ID, A.FM_CS_ID,";
            sqlText = sqlText + " B.HBL_NO, ";
            sqlText = sqlText + " C.ONDATE AS ETD, ";
            sqlText = sqlText + " (CASE ";
            sqlText = sqlText + " WHEN C.PORT_4_A_DATE IS NOT NULL AND RTRIM(C.PORT_4_A_DATE) <> ''  THEN C.PORT_4_A_DATE ";
            sqlText = sqlText + " WHEN C.ARR_DATE IS NOT NULL AND RTRIM(C.ARR_DATE) <> ''  THEN C.ARR_DATE ";
            sqlText = sqlText + " WHEN C.PORT_2_A_DATE IS NOT NULL AND RTRIM(C.PORT_2_A_DATE) <> ''  THEN C.PORT_2_A_DATE ";
            sqlText = sqlText + " ELSE C.PORT_1_A_DATE ";
            sqlText = sqlText + " END) AS ETA,  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.DIRECT_BL = 'Y' THEN E.BL_PRINT_ISSUE_DATE  ";
            sqlText = sqlText + " ELSE C.BL_PRINT_ISSUE_DATE ";
            sqlText = sqlText + " END) AS BL_PRINT_ISSUE_DATE, ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.DIRECT_BL = 'Y' THEN E.BL_PRINT_ISSUE_ID ";
            sqlText = sqlText + " ELSE C.BL_PRINT_ISSUE_ID ";
            sqlText = sqlText + " END) AS BL_PRINT_ISSUE_ID,     ";             
            sqlText = sqlText + " C.BL_TYPE, '', ";
            sqlText = sqlText + " D.S_CLOSE, ";
            sqlText = sqlText + " '' AS SR_DATE, ";
            sqlText = sqlText + " '' AS EDI_SEND, ";
            sqlText = sqlText + " G.HBL_NO AS INV_HBL_NO, ";
            sqlText = sqlText + " H.HBL_NO AS EXP_HBL_NO, ";
            sqlText = sqlText + " I.HBL_NO AS PTN_HBL_NO, ";
            sqlText = sqlText + " '' AS SHIPPING_ADVICE_PRINT_DATE ";
            sqlText = sqlText + " FROM  ";
            sqlText = sqlText + " F_OM_BOOKING A  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_HOUSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CLOSE D ON B.HBL_NO = D.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_MASTER E ON B.MBL_NO = E.MBL_NO AND E.MBL_NO <> ''";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_INV_MAIN GROUP BY HBL_NO) G ON C.HBL_NO = G.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_EXPENSE GROUP BY HBL_NO) H ON C.HBL_NO = H.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_PTN_MAIN GROUP BY HBL_NO) I ON C.HBL_NO = I.HBL_NO ";
            sqlText = sqlText + " WHERE ";           
            sqlText = sqlText + " A.ship_method = 'A' ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' "; 
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";            
            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Dashboard_Account(string sArg_CS_ID, string sArg_Sales_ID, string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT A.BOOKING_DT, A.B_REF_NO ,A.CUST_ID ,A.CUST_NAME, A.SHIP_METHOD, A.SHIP_TYPE, A.CIPL_DATE, A.PICKUP_TM,";
            sqlText = sqlText + " A.TRUCK_NAME, A.TRUCK_PICKUP_MAIL_ORDER_TM, A.TRUCK_PICKUP_ACTUAL_TM, A.TRUCK_ARRIVAL_ACTUAL_TM, A.OMS_JOB_CLOSE, A.FM_SALES_ID, A.FM_CS_ID,";
            sqlText = sqlText + " B.HBL_NO, ";
            sqlText = sqlText + " C.ETD AS ETD, C.ETA AS ETA, C.BL_PRINT_ISSUE_DATE AS BL_PRINT_ISSUE_DATE, C.BL_PRINT_ISSUE_ID AS BL_PRINT_ISSUE_ID, C.BL_TYPE, C.BL_TYPE_1,";
            sqlText = sqlText + " D.S_CLOSE, ";
            sqlText = sqlText + " E.F_WDT AS SR_DATE, ";
            sqlText = sqlText + " F.SEND_DATE AS EDI_SEND, ";
            sqlText = sqlText + " G.HBL_NO AS INV_HBL_NO, ";
            sqlText = sqlText + " H.HBL_NO AS EXP_HBL_NO, ";
            sqlText = sqlText + " I.HBL_NO AS PTN_HBL_NO, ";
            sqlText = sqlText + " J.SHIPPING_ADVICE_PRINT_DATE AS SHIPPING_ADVICE_PRINT_DATE ";
            sqlText = sqlText + " FROM  ";
            sqlText = sqlText + " F_OM_BOOKING A  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_HOUSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_CLOSE D ON B.HBL_NO = D.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SO_SR E ON C.CONSOL_NO = E.CONSOL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_E_MANIFEST F ON C.MBL_NO = F.MBL_NO AND F.SEND_CHASU = '1'";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_INV_MAIN GROUP BY HBL_NO) G ON C.HBL_NO = G.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_EXPENSE GROUP BY HBL_NO) H ON C.HBL_NO = H.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_SS_PTN_MAIN GROUP BY HBL_NO) I ON C.HBL_NO = I.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_MASTER J ON C.MBL_NO = J.MBL_NO AND J.MBL_NO <> '' ";
            sqlText = sqlText + " WHERE  ";
            sqlText = sqlText + " A.ship_method = 'S' ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";             
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";

            //===== Sea Outbound  : ETD, Sea Inbound ETA 기준
            //sqlText = sqlText + " AND (A.BOOKING_DT >= '" + sArg_Date1 + "' AND A.BOOKING_DT <= '" + sArg_Date2 + "') ";
            sqlText = sqlText + " AND ((A.SHIP_METHOD = 'S' AND A.SHIP_TYPE = 'O' AND  (A.PORT_1_ETD >= '" + sArg_Date1 + "' AND A.PORT_1_ETD <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'S' AND A.SHIP_TYPE = 'I' AND (A.PORT_1_ETA >= '" + sArg_Date1 + "' AND A.PORT_1_ETA <= '" + sArg_Date2 + "') ) ) ";

            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " UNION ";
            sqlText = sqlText + " SELECT A.BOOKING_DT, A.B_REF_NO ,A.CUST_ID ,A.CUST_NAME, A.SHIP_METHOD, A.SHIP_TYPE, A.CIPL_DATE, A.PICKUP_TM, ";
            sqlText = sqlText + " A.TRUCK_NAME, A.TRUCK_PICKUP_MAIL_ORDER_TM, A.TRUCK_PICKUP_ACTUAL_TM, A.TRUCK_ARRIVAL_ACTUAL_TM, A.OMS_JOB_CLOSE, A.FM_SALES_ID, A.FM_CS_ID,";
            sqlText = sqlText + " B.HBL_NO, ";
            sqlText = sqlText + " C.ONDATE AS ETD, ";
            sqlText = sqlText + " (CASE ";
            sqlText = sqlText + " WHEN C.PORT_4_A_DATE IS NOT NULL AND RTRIM(C.PORT_4_A_DATE) <> ''  THEN C.PORT_4_A_DATE ";
            sqlText = sqlText + " WHEN C.ARR_DATE IS NOT NULL AND RTRIM(C.ARR_DATE) <> ''  THEN C.ARR_DATE ";
            sqlText = sqlText + " WHEN C.PORT_2_A_DATE IS NOT NULL AND RTRIM(C.PORT_2_A_DATE) <> ''  THEN C.PORT_2_A_DATE ";
            sqlText = sqlText + " ELSE C.PORT_1_A_DATE ";
            sqlText = sqlText + " END) AS ETA,  ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.DIRECT_BL = 'Y' THEN E.BL_PRINT_ISSUE_DATE  ";
            sqlText = sqlText + " ELSE C.BL_PRINT_ISSUE_DATE ";
            sqlText = sqlText + " END) AS BL_PRINT_ISSUE_DATE, ";
            sqlText = sqlText + " (CASE  ";
            sqlText = sqlText + " WHEN A.DIRECT_BL = 'Y' THEN E.BL_PRINT_ISSUE_ID ";
            sqlText = sqlText + " ELSE C.BL_PRINT_ISSUE_ID ";
            sqlText = sqlText + " END) AS BL_PRINT_ISSUE_ID,     ";
            sqlText = sqlText + " C.BL_TYPE, '', ";
            sqlText = sqlText + " D.S_CLOSE, ";
            sqlText = sqlText + " '' AS SR_DATE, ";
            sqlText = sqlText + " '' AS EDI_SEND, ";
            sqlText = sqlText + " G.HBL_NO AS INV_HBL_NO, ";
            sqlText = sqlText + " H.HBL_NO AS EXP_HBL_NO, ";
            sqlText = sqlText + " I.HBL_NO AS PTN_HBL_NO, ";
            sqlText = sqlText + " '' AS SHIPPING_ADVICE_PRINT_DATE ";
            sqlText = sqlText + " FROM  ";
            sqlText = sqlText + " F_OM_BOOKING A  ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_HOUSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CLOSE D ON B.HBL_NO = D.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_MASTER E ON B.MBL_NO = E.MBL_NO AND E.MBL_NO <> '' ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_INV_MAIN GROUP BY HBL_NO) G ON C.HBL_NO = G.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_EXPENSE GROUP BY HBL_NO) H ON C.HBL_NO = H.HBL_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN (SELECT HBL_NO FROM F_AA_PTN_MAIN GROUP BY HBL_NO) I ON C.HBL_NO = I.HBL_NO ";
            sqlText = sqlText + " WHERE ";
            sqlText = sqlText + " A.ship_method = 'A' ";
            if (sArg_CS_ID != "")
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
            if (sArg_Sales_ID != "")
                sqlText = sqlText + " AND A.FM_SALES_ID = '" + sArg_Sales_ID + "' ";             
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";

            //===== Air Outbound  : ETD, Air Inbound ETA 기준
            //sqlText = sqlText + " AND (A.BOOKING_DT >= '" + sArg_Date1 + "' AND A.BOOKING_DT <= '" + sArg_Date2 + "') ";
            sqlText = sqlText + " AND ((A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'O' AND (A.PORT_1_ETD >= '" + sArg_Date1 + "' AND A.PORT_1_ETD <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_3_ETA >= '" + sArg_Date1 + "' AND A.PORT_3_ETA <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_2_ETA >= '" + sArg_Date1 + "' AND A.PORT_2_ETA <= '" + sArg_Date2 + "') ) ";
            sqlText = sqlText + " OR (A.SHIP_METHOD = 'A' AND A.SHIP_TYPE = 'I' AND (A.PORT_1_ETA >= '" + sArg_Date1 + "' AND A.PORT_1_ETA <= '" + sArg_Date2 + "') )) ";

            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO ASC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Not_Close()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT COUNT(FM_CS_ID) AS NOT_CLOSE_COUNT, FM_CS_ID, FM_CS_NAME FROM ";
            sqlText = sqlText + " ( ";
            sqlText = sqlText + " SELECT A.FM_CS_ID, A.FM_CS_NAME FROM  ";
            sqlText = sqlText + " F_OM_BOOKING A ";
           // sqlText = sqlText + " LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
           // sqlText = sqlText + " LEFT OUTER JOIN F_SS_CLOSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " WHERE ";
            sqlText = sqlText + " A.SHIP_METHOD = 'S' ";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";
            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " UNION ALL ";
            sqlText = sqlText + " SELECT A.FM_CS_ID, A.FM_CS_NAME FROM ";
            sqlText = sqlText + " F_OM_BOOKING A ";
           // sqlText = sqlText + " LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
           // sqlText = sqlText + " LEFT OUTER JOIN F_AA_CLOSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " WHERE ";
            sqlText = sqlText + " A.SHIP_METHOD = 'A' ";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190801' ";
            sqlText = sqlText + " AND ISNULL(A.OMS_JOB_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " ) A ";
            sqlText = sqlText + " GROUP BY FM_CS_ID, FM_CS_NAME ";
            sqlText = sqlText + " ORDER BY COUNT(FM_CS_ID) DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Not_Job_Close()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT COUNT(FM_CS_ID) AS NOT_CLOSE_COUNT, FM_CS_ID, FM_CS_NAME FROM   ";
            sqlText = sqlText + " ( ";
            sqlText = sqlText + " SELECT A.FM_CS_ID, A.FM_CS_NAME ";
            sqlText = sqlText + " FROM   F_OM_BOOKING A   ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_SS_CLOSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " WHERE  A.SHIP_METHOD = 'S'   ";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190901' "; 
            sqlText = sqlText + " AND ISNULL(C.S_CLOSE,'')<>'Y'  ";
            sqlText = sqlText + " UNION ALL ";
            sqlText = sqlText + " SELECT A.FM_CS_ID, A.FM_CS_NAME ";
            sqlText = sqlText + " FROM   F_OM_BOOKING A   ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " LEFT OUTER JOIN F_AA_CLOSE C ON B.HBL_NO = C.HBL_NO ";
            sqlText = sqlText + " WHERE  A.SHIP_METHOD = 'A' ";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20190901' "; 
            sqlText = sqlText + " AND ISNULL(C.S_CLOSE,'')<>'Y' ";
            sqlText = sqlText + " ) A   ";
            sqlText = sqlText + " GROUP BY FM_CS_ID, FM_CS_NAME ";
            sqlText = sqlText + " ORDER BY COUNT(FM_CS_ID) DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string update_OMS_Job_Close(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " OMS_JOB_CLOSE = 'Y'  " +                           
                            " WHERE " +
                            " B_REF_NO  = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }
        
    }
}
