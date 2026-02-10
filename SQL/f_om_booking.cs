
using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    public class f_om_booking
    {
        //=====
        public static DataTable get_Booking(string sArg_Booking_No)
        {
            //=====
            DataTable dt_Booking = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE  B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking.Clear();
            dt_Booking.Load(dr);

            return dt_Booking;

        }

        public static DataTable NEW_get_Booking(string sArg_Booking_No, string sArg_Ship_Method, string sArg_Ship_Type)
        {
            //=====
            DataTable dt_Booking = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE B_REF_NO = " + "'" + sArg_Booking_No + "' ";
            sqlText = sqlText + " AND SHIP_METHOD = '" + sArg_Ship_Method + "' ";
            sqlText = sqlText + " AND SHIP_TYPE = '" + sArg_Ship_Type + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking.Clear();
            dt_Booking.Load(dr);

            return dt_Booking;

        }

        public static SqlDataReader get_Booking(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") ORDER BY BOOKING_DT DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_CS_ID(string sArg_CS_ID, string sArg_Ship_Method, string sArg_Ship_Type)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Ship_Method == "S")
            {
                sqlText = sqlText + " SELECT A.SHIP_METHOD, A.SHIP_TYPE, A.B_REF_NO, A.CUST_NAME,  ";
                sqlText = sqlText + " A.PORT_1_ETD, A.PORT_1_ETA, A.PORT_2_ETD, A.PORT_2_ETA, A.PORT_3_ETD, A.PORT_3_ETA, ";
                sqlText = sqlText + " A.FM_CS_ID, A.FM_CS_NAME, C.MBL_NO, B.HBL_NO  FROM   F_OM_BOOKING A     ";
                sqlText = sqlText + " LEFT OUTER JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO   ";
                sqlText = sqlText + " LEFT OUTER JOIN F_SS_HOUSE C ON B.HBL_NO = C.HBL_NO ";
                sqlText = sqlText + " LEFT OUTER JOIN F_SS_CLOSE D ON B.HBL_NO = D.HBL_NO   ";
                sqlText = sqlText + " WHERE  A.SHIP_METHOD = 'S'     ";
                sqlText = sqlText + " AND A.BOOKING_DT >= '20190901'   ";
                sqlText = sqlText + " AND ISNULL(D.S_CLOSE,'')<>'Y'    ";
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_Ship_Type + "' ";
                if (sArg_Ship_Type == "O")
                    sqlText = sqlText + " ORDER BY PORT_1_ETD DESC ";
                else
                    sqlText = sqlText + " ORDER BY PORT_1_ETA DESC ";
            }
            else
            {
                sqlText = sqlText + " SELECT A.SHIP_METHOD, A.SHIP_TYPE, A.B_REF_NO, A.CUST_NAME,  ";
                sqlText = sqlText + " A.PORT_1_ETD, A.PORT_1_ETA, A.PORT_2_ETD, A.PORT_2_ETA, A.PORT_3_ETD, A.PORT_3_ETA, ";
                sqlText = sqlText + " A.FM_CS_ID, A.FM_CS_NAME, B.MBL_NO, B.HBL_NO  FROM   F_OM_BOOKING A     ";
                sqlText = sqlText + " LEFT OUTER JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO   ";
                sqlText = sqlText + " LEFT OUTER JOIN F_AA_CLOSE C ON B.HBL_NO = C.HBL_NO   ";
                sqlText = sqlText + " WHERE  A.SHIP_METHOD = 'A'   ";
                sqlText = sqlText + " AND A.BOOKING_DT >= '20190901'  ";
                sqlText = sqlText + " AND ISNULL(C.S_CLOSE,'')<>'Y' ";
                sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_Ship_Type + "' ";
                if (sArg_Ship_Type == "O")
                    sqlText = sqlText + " ORDER BY PORT_1_ETD DESC ";
                else
                    sqlText = sqlText + " ORDER BY PORT_1_ETA DESC ";
            }
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_No(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_NO = " + "'" + sArg_Booking_No + "'  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_No2(string sArg_Booking_No, string sArg_B_Ref_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_NO = " + "'" + sArg_Booking_No + "' AND B_REF_NO <> " + "'" + sArg_B_Ref_No + "' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //===== Unused Booking Data
        public static SqlDataReader get_Booking_Unused(string sArg_Date1, string sArg_Date2, string sArg_SA, string sArg_IO, string sArg_CS_ID)
        {
            //=====
            string sqlText = null;

            if (sArg_SA == "S")
            {
                sqlText = " SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
                sqlText = sqlText + " WHERE B.B_REF_NO IS NULL ";
                sqlText = sqlText + " AND (A.BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "A.BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ")";
                sqlText = sqlText + " AND A.SHIP_METHOD = 'S' ";
                sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
                if (sArg_IO != "A")
                    sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_IO + "' ";
                if (sArg_CS_ID != "")
                    sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + " ORDER BY A.BOOKING_DT DESC ";
            }
            else if (sArg_SA == "A")
            {
                sqlText = " SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
                sqlText = sqlText + " WHERE B.B_REF_NO IS NULL ";
                sqlText = sqlText + " AND (A.BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "A.BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ")";
                sqlText = sqlText + " AND A.SHIP_METHOD = 'A' ";
                sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
                if (sArg_IO != "A")
                    sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_IO + "' ";
                if (sArg_CS_ID != "")
                    sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + " ORDER BY A.BOOKING_DT DESC ";
            }
            else
            {
                sqlText = " SELECT * FROM ( ";
                sqlText = sqlText + "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
                sqlText = sqlText + " WHERE B.B_REF_NO IS NULL ";
                sqlText = sqlText + " AND (A.BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "A.BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ")";
                sqlText = sqlText + " AND A.SHIP_METHOD = 'S' ";
                sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
                if (sArg_IO != "A")
                    sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_IO + "' ";
                if (sArg_CS_ID != "")
                    sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + " UNION ";
                sqlText = sqlText + " SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO ";
                sqlText = sqlText + " WHERE B.B_REF_NO IS NULL ";
                sqlText = sqlText + " AND (A.BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "A.BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ")";
                sqlText = sqlText + " AND A.SHIP_METHOD = 'A' ";
                sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
                if (sArg_IO != "A")
                    sqlText = sqlText + " AND A.SHIP_TYPE = '" + sArg_IO + "' ";
                if (sArg_CS_ID != "")
                    sqlText = sqlText + " AND A.FM_CS_ID = '" + sArg_CS_ID + "' ";
                sqlText = sqlText + ") AS UNIONRESULT ORDER BY BOOKING_DT DESC ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Unused_Count()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT FM_CS_ID, COUNT(*) FROM ( ";
            sqlText = sqlText + " SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO ";
            sqlText = sqlText + " WHERE B.B_REF_NO IS NULL";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20200101'";
            sqlText = sqlText + " AND A.SHIP_METHOD = 'S'";
            sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
            sqlText = sqlText + " UNION ";
            sqlText = sqlText + " SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO  ";
            sqlText = sqlText + " WHERE B.B_REF_NO IS NULL ";
            sqlText = sqlText + " AND A.BOOKING_DT >= '20200101' ";
            sqlText = sqlText + " AND A.SHIP_METHOD = 'A'  ";
            sqlText = sqlText + " AND (A.CARGO_TYPE <> 'TRUCKING' OR A.CARGO_TYPE IS NULL)";
            sqlText = sqlText + " ) AS UNIONRESULT GROUP BY FM_CS_ID ORDER BY FM_CS_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static SqlDataReader get_Booking_SA(string sArg_Date1, string sArg_Date2, string sArg_SA, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_IO == "A")
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " booking_dt >='20200101'AND" +
                                                    " (booking_dt >= " + "'" + sArg_Date1 + "'" + " AND " + "booking_dt <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                    "  SHIP_METHOD = '" + sArg_SA + "'  ORDER BY   CASE WHEN docu_c_tm = '' THEN 1 ELSE 0 END, docu_c_tm ASC, booking_dt ASC   ";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " booking_dt >='20200101' AND" +
                                                    " (booking_dt >= " + "'" + sArg_Date1 + "'" + " AND " + "booking_dt <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                    " SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                    " SHIP_METHOD = '" + sArg_SA + "'  ORDER BY   CASE WHEN docu_c_tm = '' THEN 1 ELSE 0 END, docu_c_tm ASC, booking_dt ASC   ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_No(string sArg_BookingNo, string sArg_SA, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_IO == "A")
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " booking_dt >='20200101'AND"+
                                                    " b_ref_no = '" + sArg_BookingNo + "' AND " +
                                                    "  SHIP_METHOD = '" + sArg_SA + "' ORDER BY BOOKING_DT DESC, B_REF_NO DESC ";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " booking_dt >='20200101'AND" +
                                                    " b_ref_no = '" + sArg_BookingNo + "' AND " +
                                                    " SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                    " SHIP_METHOD = '" + sArg_SA + "'  ORDER BY BOOKING_DT DESC, B_REF_NO DESC ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_SA_Not_OrderSheet(string sArg_SA, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====            
            if (sArg_IO == "A")
            {
                if (sArg_SA == "A")
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " booking_dt >='20200101'AND" +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " A.SHIP_METHOD = '" + sArg_SA + "'  " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
                else
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " booking_dt >='20200101'AND" +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " A.SHIP_METHOD = '" + sArg_SA + "'  " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
            }
            else
            {
                if (sArg_SA == "A")
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " booking_dt >='20200101'AND" +
                                                        " A.SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                        " BACK_OFFICE = 'Y' " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
                else
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " booking_dt >='20200101'AND" +
                                                        " A.SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                        " BACK_OFFICE = 'Y' " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_SA_CIPL(string sArg_Date1, string sArg_Date2, string sArg_SA, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====            
            if (sArg_IO == "A")
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " (CIPL_DATE >= " + "'" + sArg_Date1 + "0000'" + " AND " + "CIPL_DATE <= " + "'" + sArg_Date2 + "2359'" + ") AND " +
                                                    " SHIP_METHOD = '" + sArg_SA + "' AND BACK_OFFICE = 'Y' ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE " +
                                                    " (CIPL_DATE >= " + "'" + sArg_Date1 + "0000'" + " AND " + "CIPL_DATE <= " + "'" + sArg_Date2 + "2359'" + ") AND " +
                                                    " SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                    " SHIP_METHOD = '" + sArg_SA + "' AND BACK_OFFICE = 'Y' ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_SA_CIPL_Not_OrderSheet(string sArg_SA, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====            
            if (sArg_IO == "A")
            {
                if (sArg_SA == "A")
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " A.SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                        " A.BACK_OFFICE = 'Y' " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
                else
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                       " B.B_REF_NO IS NULL AND " +
                                                       " A.CIPL_DATE IS NOT NULL AND " +
                                                       " A.SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                       " A.BACK_OFFICE = 'Y' " +
                                                       " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
            }
            else
            {
                if (sArg_SA == "A")
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_AA_CUSTOMER_B B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " A.SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                        " BACK_OFFICE = 'Y' " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
                else
                {
                    sqlText = "SELECT A.* FROM F_OM_BOOKING A LEFT JOIN F_SS_ORDER_SHEET B ON A.B_REF_NO = B.B_REF_NO WHERE " +
                                                        " A.SHIP_TYPE = '" + sArg_IO + "' AND " +
                                                        " B.B_REF_NO IS NULL AND " +
                                                        " A.CIPL_DATE IS NOT NULL AND " +
                                                        " SHIP_METHOD = '" + sArg_SA + "' AND " +
                                                        " BACK_OFFICE = 'Y' " +
                                                        " ORDER BY CIPL_DATE DESC, B_REF_NO DESC ";
                }
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_ETA_CUST(string sArg_Date1, string sArg_Date2, string sArg_Cust_ID, string sArg_IO)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (PORT_1_ETA >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETA <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                       " CUST_ID     = " + "'" + sArg_Cust_ID + "'" + " AND " + "SHIP_TYPE = " + "'" + sArg_IO + "'" +
                                                       " ORDER BY PORT_1_ETA DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_1(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Hbl(string sArg_Hbl_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE HBL_NO = " + "'" + sArg_Hbl_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Mbl(string sArg_Mbl_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE MBL_NO = " + "'" + sArg_Mbl_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_1(string sArg_Date1, string sArg_Date2, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") " + " AND " +
                                                       " TRUCK_ID    = " + "'" + sArg_Truck_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Pickup_Date(string sArg_Date1, string sArg_Date2, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (SUBSTRING(PICKUP_TM, 1, 8) >= " + "'" + sArg_Date1.Substring(0, 8) + "'" + " AND " + "SUBSTRING(PICKUP_TM, 1, 8) <= " + "'" + sArg_Date2.Substring(0, 8) + "'" + ") " + " AND " +
                                                       " TRUCK_ID    = " + "'" + sArg_Truck_Code + "'" + " ORDER BY PICKUP_TM DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //===== Order Mail 발송건
        public static SqlDataReader get_Booking_Web_Truck_Status(string sArg_Date1, string sArg_Date2, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (SUBSTRING(PICKUP_TM, 1, 8) >= " + "'" + sArg_Date1.Substring(0, 8) + "'";
            sqlText = sqlText + " AND " + "SUBSTRING(PICKUP_TM, 1, 8) <= " + "'" + sArg_Date2.Substring(0, 8) + "'" + ") ";
            sqlText = sqlText + " AND (TRUCK_ID <> 'ABC008' AND TRUCK_ID <> 'WON189') ";
            sqlText = sqlText + " AND TRUCK_PICKUP_MAIL_ORDER_TM <> '' ";   //=====  오더메일 체크
            if (sArg_Truck_Code != "")
                sqlText = sqlText + " AND " + " TRUCK_ID    = " + "'" + sArg_Truck_Code + "'";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //===== Order Mail 발송 유무에 상관 없이 
        public static SqlDataReader get_Booking_Web_Truck_Status_Order_NoCheck(string sArg_Date1, string sArg_Date2, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;
            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (SUBSTRING(PICKUP_TM, 1, 8) >= " + "'" + sArg_Date1.Substring(0, 8) + "'";
            sqlText = sqlText + " AND " + "SUBSTRING(PICKUP_TM, 1, 8) <= " + "'" + sArg_Date2.Substring(0, 8) + "'" + ") ";
            sqlText = sqlText + " AND (TRUCK_ID <> 'ABC008' AND TRUCK_ID <> 'WON189') ";

            if (sArg_Truck_Code != "")
                sqlText = sqlText + " AND " + " TRUCK_ID    = " + "'" + sArg_Truck_Code + "'";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_EDI_Truck_Status(string sArg_Date1, string sArg_Date2, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (SUBSTRING(PICKUP_TM, 1, 8) >= " + "'" + sArg_Date1.Substring(0, 8) + "'";
            sqlText = sqlText + " AND " + "SUBSTRING(PICKUP_TM, 1, 8) <= " + "'" + sArg_Date2.Substring(0, 8) + "'" + ") ";
            if (sArg_Truck_Code != "")
                sqlText = sqlText + " AND " + " TRUCK_ID    = " + "'" + sArg_Truck_Code + "'";
            sqlText = sqlText + " ORDER BY PICKUP_TM DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_1(string sArg_Booking_No, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND B_REF_NO = " + "'" + sArg_Booking_No + "'" + " AND " + "TRUCK_ID = " + "'" + sArg_Truck_Code + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_Booking_1(string sArg_Date1, string sArg_Date2, string sArg_Key_Code, string sFlag)
        {
            //=====
            string sqlText = null;

            //=====
            if (sFlag == "CUSTOMER")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "CUST_ID     = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "ETD")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (PORT_1_ETD >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETD <= " + "'" + sArg_Date2 + "'" + ")" +
                                                            " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "ETA")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (PORT_1_ETA >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETA <= " + "'" + sArg_Date2 + "'" + ")" +
                                                            " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "POL")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE  BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POL_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "POD")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POD_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "SALES")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_SALES_ID = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "CS")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_CS_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "OP")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE BOOKING_DT >= '20200101' AND (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_OP_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_2(string sArg_Date, string sArg_Key_Code, string sArg_Search_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Search_Flag == "PICKUP")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE SUBSTRING(PICKUP_TM, 1, 8) = " + "'" + sArg_Date + "'" + " AND " +
                                                          " FM_CS_ID                   = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            if (sArg_Search_Flag == "DOCUMENT")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE SUBSTRING(DOCU_C_TM, 1, 8) = " + "'" + sArg_Date + "'" + " AND " +
                                                          " FM_CS_ID                   = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            if (sArg_Search_Flag == "ETD")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE PORT_1_ETD = " + "'" + sArg_Date + "'" + " AND " +
                                                          " SHIP_TYPE    = 'O' AND FM_CS_ID   = " + "'" + sArg_Key_Code + "'" +
                          " UNION " +
                          "SELECT * FROM F_OM_BOOKING WHERE PORT_1_ETA = " + "'" + sArg_Date + "'" + " AND " +
                                                          " SHIP_TYPE    = 'I' AND FM_CS_ID   = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_2(string sArg_Date1, string sArg_Date2, string sArg_Key_Code, string sArg_Search_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Search_Flag == "PICKUP")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (SUBSTRING(PICKUP_TM, 1, 8) >= " + "'" + sArg_Date1 + "'" + " AND " + "SUBSTRING(PICKUP_TM, 1, 8) <= " + "'" + sArg_Date2 + "'" + " ) " + " AND " +
                                                          " FM_CS_ID                   = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            if (sArg_Search_Flag == "DOCUMENT")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (SUBSTRING(booking_dt, 1, 8) >= " + "'" + sArg_Date1 + "'" + " AND " + "SUBSTRING(booking_dt, 1, 8) <= " + "'" + sArg_Date2 + "'" + " ) " + " AND " +
                                                          " FM_CS_ID                   = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            if (sArg_Search_Flag == "ETD")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (PORT_1_ETD >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETD <= " + "'" + sArg_Date2 + "'" + " ) " + " AND " +
                                                          " SHIP_TYPE    = 'O' AND FM_CS_ID = " + "'" + sArg_Key_Code + "'" +
                          " UNION " +
                          "SELECT * FROM F_OM_BOOKING WHERE (PORT_1_ETA >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETA <= " + "'" + sArg_Date2 + "'" + " ) " + " AND " +
                                                          " SHIP_TYPE    = 'I' AND FM_CS_ID = " + "'" + sArg_Key_Code + "'" + " ORDER BY B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_2(string sArg_Date1, string sArg_Date2, string sArg_Key_Code, string sFlag, string sArg_Search_Flag)
        {
            //=====
            string sqlText = null;
            string sSearch_Flag = "";

            switch (sArg_Search_Flag.Trim())
            {
                case "Booking Date":
                    sSearch_Flag = "BOOKING_DT";
                    break;
                case "ETD Date":
                    sSearch_Flag = "PORT_1_ETD";
                    break;
                case "ETA Date":
                    sSearch_Flag = "PORT_1_ETA";
                    break;
            }

            //=====
            if (sFlag == "BOOKING")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ")" +
                                                            " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";
            if (sFlag == "CUSTOMER")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "CUST_ID     = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "POL")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POL_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "POD")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POD_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "SALES")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_SALES_ID = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "CS")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_CS_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            if (sFlag == "OP")
                sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_OP_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_3(string sArg_Date1, string sArg_Date2, string sArg_Cust_ID, string sArg_FM_Sales, string sArg_FM_CS, string sArg_FM_OP, string sArg_Search_Flag,
                                                  string sArg_Booking_No, string sArg_B_Ref_No, string sArg_Vessel_Name)
        {
            //=====
            string sqlText = null;
            string sSearch_Flag = "";

            switch (sArg_Search_Flag.Trim())
            {
                case "Booking Date":
                    sSearch_Flag = "BOOKING_DT";
                    break;
                case "ETD Date":
                    sSearch_Flag = "PORT_1_ETD";
                    break;
                case "ETA Date":
                    sSearch_Flag = "PORT_1_ETA";
                    break;
            }

            //=====           
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ")";

            if (sArg_B_Ref_No != "") sqlText = "SELECT * FROM F_OM_BOOKING WHERE B_REF_NO LIKE " + "'%" + sArg_B_Ref_No + "%'" + "   ";

            if (sArg_Cust_ID != "") sqlText = sqlText + " AND " + "CUST_ID = " + "'" + sArg_Cust_ID + "'" + "   ";

            if (sArg_FM_Sales != "") sqlText = sqlText + " AND " + "FM_SALES_ID = " + "'" + sArg_FM_Sales + "'" + "   ";

            if (sArg_FM_CS != "") sqlText = sqlText + " AND " + "FM_CS_ID = " + "'" + sArg_FM_CS + "'" + "   ";

            if (sArg_FM_OP != "") sqlText = sqlText + " AND " + "FM_OP_ID = " + "'" + sArg_FM_OP + "'" + "   ";

            if (sArg_Booking_No != "") sqlText = sqlText + " AND " + "BOOKING_NO LIKE " + "'%" + sArg_Booking_No + "%'" + "   ";

            if (sArg_Vessel_Name != "") sqlText = sqlText + " AND " + "VESSEL LIKE " + "'%" + sArg_Vessel_Name + "%'" + "   ";


            sqlText = sqlText + " ORDER BY BOOKING_DT DESC, B_REF_NO DESC  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_1_J(string sArg_Date1, string sArg_Date2, string sArg_Key_Code, string sFlag, string sArg_Search_Flag)
        {
            //=====
            string sqlText = null;
            string sSearch_Flag = "";

            switch (sArg_Search_Flag.Trim())
            {
                case "Booking Date":
                    sSearch_Flag = "BOOKING_DT";
                    break;
                case "ETD Date":
                    sSearch_Flag = "PORT_1_ETD";
                    break;
                case "ETA Date":
                    sSearch_Flag = "PORT_1_ETA";
                    break;
            }

            //=====
            if (sFlag == "CUSTOMER")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "CUST_ID     = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "ETD")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (PORT_1_ETD >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETD <= " + "'" + sArg_Date2 + "'" + ") " +
                                                           " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";
            if (sFlag == "ETA")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (PORT_1_ETA >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETA <= " + "'" + sArg_Date2 + "'" + ") " +
                                                           " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "POL")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POL_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "POD")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                    "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POD_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "SALES")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                    "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_SALES_ID = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "CS")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                   "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                           "FM_CS_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "OP")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                   "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "FM_OP_ID    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "POL")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                   "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POL_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            if (sFlag == "POD")
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                   "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                            "POD_CODE    = " + "'" + sArg_Key_Code + "'" + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Search(string sArg_Date1, string sArg_Date2, string sArg_Search_Flag, string sArg_Cust_Code, string sArg_Sales_Code,
                                                       string sArg_CS_Code, string sArg_POL_Code, string sArg_POD_Code, string sArg_Booking_No, string sArg_B_Ref_No)
        {
            //=====
            string sqlText = null;
            string sSearch_Flag = "";

            switch (sArg_Search_Flag.Trim())
            {
                case "Booking Date":
                    sSearch_Flag = "A.BOOKING_DT";
                    break;
                case "ETD Date":
                    sSearch_Flag = "A.PORT_1_ETD";
                    break;
                case "ETA Date":
                    sSearch_Flag = "A.PORT_1_ETA";
                    break;
            }

            if (sArg_Date1 != "" && sArg_Date2 != "")
            {
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") ";
            }
            else
            {
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE (" + sSearch_Flag + " >= " + "'" + sArg_Date1 + "'" + " AND " + sSearch_Flag + " <= " + "'" + sArg_Date2 + "'" + ") ";
            }

            if (sArg_B_Ref_No != "")
            {
                sqlText = "SELECT * FROM F_OM_BOOKING A LEFT OUTER JOIN F_OM_B_ADD_CUSTOMER B ON A.B_REF_NO = B.B_REF_NO LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                     "WHERE " + "A.B_REF_NO LIKE " + "'%" + sArg_B_Ref_No + "%'" + "   "; ;
            }

            if (sArg_Cust_Code != "") sqlText = sqlText + " AND " + "A.CUST_ID = " + "'" + sArg_Cust_Code + "'" + "   ";

            if (sArg_Sales_Code != "") sqlText = sqlText + " AND " + "A.FM_SALES_ID = " + "'" + sArg_Sales_Code + "'" + "   ";

            if (sArg_CS_Code != "") sqlText = sqlText + " AND " + "A.FM_CS_ID = " + "'" + sArg_CS_Code + "'" + "   ";

            if (sArg_POL_Code != "") sqlText = sqlText + " AND " + "A.POL_CODE = " + "'" + sArg_POL_Code + "'" + "   ";

            if (sArg_POD_Code != "") sqlText = sqlText + " AND " + "A.POD_CODE = " + "'" + sArg_POD_Code + "'" + "   ";

            if (sArg_Booking_No != "") sqlText = sqlText + " AND " + "A.BOOKING_NO LIKE " + "'%" + sArg_Booking_No + "%'" + "   ";

            sqlText = sqlText + " ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC  ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_Group_1(string sArg_Date1, string sArg_Date2, string sArg_Key_Code)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT " + sArg_Key_Code + ", COUNT(*) FROM F_OM_BOOKING WHERE (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") " +
                                                                                      "GROUP BY " + sArg_Key_Code;

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_SEA_IN_ETA_Date(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (PORT_1_ETA >= " + "'" + sArg_Date1 + "'" + " AND " + "PORT_1_ETA <= " + "'" + sArg_Date2 + "'" + ") AND " +
                                                       " SHIP_METHOD = 'S' AND SHIP_TYPE = 'I' ORDER BY PORT_1_ETA DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader getBooking_J(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "select * from f_om_booking A LEFT OUTER JOIN f_om_b_add_customer B ON A.b_ref_no = B.b_ref_no LEFT OUTER JOIN F_OM_TRUCK_EDI C ON A.B_REF_NO = C.B_REF_NO " +
                                                   "WHERE (A.booking_dt >= '" + sArg_Date1 + "' AND A.booking_dt <= '" + sArg_Date2 + "') ORDER BY A.booking_dt DESC, A.b_ref_no DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader getBooking_J_2(string sArg_Date1, string sArg_Date2)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT A.B_REF_NO, A.CUST_NAME, A.SHIP_METHOD, A.SHIP_TYPE, C.STATUS, A.MBL_NO, B.HBL_NO, A.DIRECT_BL, A.PORT_1_ETD FROM F_OM_BOOKING A " +
                              " LEFT OUTER JOIN F_OM_HOUSE_DETAIL B ON A.B_REF_NO = B.B_REF_NO" +
                              " LEFT OUTER JOIN F_CO_CUSTOMS C ON B.HBL_NO = C.HBL_NO AND A.B_REF_NO = C.B_REF_NO " +
                              " WHERE (A.BOOKING_DT >= '" + sArg_Date1 + "' AND A.BOOKING_DT <= '" + sArg_Date2 + "') ORDER BY A.BOOKING_DT DESC, A.B_REF_NO DESC";


            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }

        public static SqlDataReader get_Booking_SalesNo_Count(string sArg_Sales_No, string sArg_Booking_YYYYMM)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Booking_YYYYMM == "")
                sqlText = "SELECT COUNT(*) AS CNT FROM f_om_booking WHERE SALES_NO = " + "'" + sArg_Sales_No + "'";
            else
                sqlText = "SELECT COUNT(*) AS CNT FROM f_om_booking WHERE " +
                                                                  " SALES_NO                    = " + "'" + sArg_Sales_No + "'" + " AND " +
                                                                  " SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_Booking_YYYYMM + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_SalesNo_Count_Foreign(string sArg_Sales_No, string sArg_Booking_YYYYMM, string sArg_DBO_Set)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Booking_YYYYMM == "")
                sqlText = "SELECT COUNT(*) AS CNT FROM " + sArg_DBO_Set + "f_om_booking WHERE SALES_NO = " + "'" + sArg_Sales_No + "'";
            else
                sqlText = "SELECT COUNT(*) AS CNT FROM " + sArg_DBO_Set + "f_om_booking WHERE " +
                                                                  " SALES_NO                    = " + "'" + sArg_Sales_No + "'" + " AND " +
                                                                  " SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_Booking_YYYYMM + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_CUST_Group(string sArg_Month)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT CUST_ID, CUST_NAME FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_Month + "'" + " GROUP BY CUST_ID, CUST_NAME ORDER BY CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_CUST_Group_YYYY(string sArg_YYYY, string sArg_CS_ID)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_CS_ID == "")
                sqlText = "SELECT CUST_ID, CUST_NAME FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 4) = " + "'" + sArg_YYYY + "'" + " GROUP BY CUST_ID, CUST_NAME ORDER BY CUST_ID ";
            else
                sqlText = "SELECT CUST_ID, CUST_NAME FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 4) = " + "'" + sArg_YYYY + "'" + " AND " + "FM_CS_ID = " + "'" + sArg_CS_ID + "'" + " " +
                                " GROUP BY CUST_ID, CUST_NAME ORDER BY CUST_ID ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_CUST_Date_Count(string sArg_CUST_ID, string sArg_Month)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT BOOKING_DT, COUNT(*) FROM F_OM_BOOKING WHERE " +
                             "CUST_ID = " + "'" + sArg_CUST_ID + "'" + " AND " + "SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_Month + "'" + "   " +
                             "GROUP BY BOOKING_DT ORDER BY BOOKING_DT ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_CUST_Date_Count_YYYY(string sArg_CUST_ID, string sArg_YYYY, string sArg_CS_ID)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_CS_ID == "")
                sqlText = "SELECT SUBSTRING(BOOKING_DT, 1, 6), COUNT(*), SUM(CONVERT(INT,PROFIT)) AS PROFIT FROM F_OM_BOOKING WHERE " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'" + " AND " + "SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_YYYY + "'" + " " +
                                 "GROUP BY SUBSTRING(BOOKING_DT, 1, 6) ORDER BY SUBSTRING(BOOKING_DT, 1, 6) ";
            else
                sqlText = "SELECT SUBSTRING(BOOKING_DT, 1, 6), COUNT(*), SUM(CONVERT(INT,PROFIT)) AS PROFIT FROM F_OM_BOOKING WHERE " +
                                 "CUST_ID  = " + "'" + sArg_CUST_ID + "'" + " AND " + "SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sArg_YYYY + "'" + " AND " +
                                 "FM_CS_ID = " + "'" + sArg_CS_ID + "'" + " " +
                                 "GROUP BY SUBSTRING(BOOKING_DT, 1, 6) ORDER BY SUBSTRING(BOOKING_DT, 1, 6) ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_Booking(string sArg_Date1, string sArg_Date2, string sArg_Flag)
        {
            //=====
            DataTable dt_Booking = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_BOOKING WHERE (BOOKING_DT >= " + "'" + sArg_Date1 + "'" + " AND " + "BOOKING_DT <= " + "'" + sArg_Date2 + "'" + ") ORDER BY BOOKING_DT DESC, B_REF_NO DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking.Clear();
            dt_Booking.Load(dr);

            return dt_Booking;
        }

        public static string get_Booking_Close(string sArg_Booking_No)
        {
            //=====
            string sqlText, sRetuen_Result;

            sqlText = "SELECT CLOSE_FLAG FROM F_OM_BOOKING WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);
            if (dr.HasRows)
            {
                dr.Read();
                sRetuen_Result = dr["CLOSE_FLAG"].ToString();
            }
            else
            {
                sRetuen_Result = "N";
            }
            dr.Close();

            return sRetuen_Result;

        }

        public static SqlDataReader get_Booking_CUST_Booking_DT()
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT CUST_ID, CUST_NAME,  MAX(BOOKING_DT), CONVERT(VARCHAR(10),GETDATE(),112), DATEDIFF(DAY, MAX(BOOKING_DT), CONVERT(NCHAR(10),GETDATE(),112)) AS D_DIFF " +
                             "FROM F_OM_BOOKING GROUP BY CUST_ID, CUST_NAME";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Booking_GROUP_Count(string sArg_Flag, string sBooking_Date)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Flag == "BL NOT INPUT")
                sqlText = "SELECT FM_OP_ID, COUNT(*) FROM F_OM_BOOKING WHERE (MBL_NO = '' OR HBL_NO = '') AND SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " GROUP BY FM_OP_ID ORDER BY FM_OP_ID ASC ";

            if (sArg_Flag == "BL INPUT")
                sqlText = "SELECT FM_OP_ID, COUNT(*) FROM F_OM_BOOKING WHERE (MBL_NO <> '' AND HBL_NO <> '') AND SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " GROUP BY FM_OP_ID ORDER BY FM_OP_ID ASC ";

            if (sArg_Flag == "CS COUNT")
                sqlText = "SELECT FM_CS_ID, COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " GROUP BY FM_CS_ID ORDER BY FM_CS_ID ASC ";

            if (sArg_Flag == "최초입력")
                sqlText = "SELECT S_ID, COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " GROUP BY S_ID ORDER BY S_ID ASC ";

            if (sArg_Flag == "OCEAN OUTBOUND")
                sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " AND " + " SHIP_METHOD = 'S' AND SHIP_TYPE = 'O' ";

            if (sArg_Flag == "OCEAN INBOUND")
                sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " AND " + " SHIP_METHOD = 'S' AND SHIP_TYPE = 'I' ";

            if (sArg_Flag == "OCEAN TRIANGLE")
                sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " AND " + " SHIP_METHOD = 'S' AND SHIP_TYPE = 'T' ";

            if (sArg_Flag == "AIR OUTBOUND")
                sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " AND " + " SHIP_METHOD = 'A' AND SHIP_TYPE = 'O' ";

            if (sArg_Flag == "AIR INBOUND")
                sqlText = "SELECT COUNT(*) FROM F_OM_BOOKING WHERE SUBSTRING(BOOKING_DT, 1, 6) = " + "'" + sBooking_Date + "'" + " AND " + " SHIP_METHOD = 'A' AND SHIP_TYPE = 'I' ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static DataTable get_House_Detail(string sArg_Booking_No)
        {
            //=====
            DataTable dt_Booking = new DataTable();
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_HOUSE_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "' ORDER BY SEQ ASC";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_Booking.Clear();
            dt_Booking.Load(dr);

            return dt_Booking;

        }

        public static SqlDataReader get_Master_Detail(string sArg_Booking_No, string sArg_Gubun_SA)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Gubun_SA == "S") sqlText = "SELECT DISTINCT H.MBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
            if (sArg_Gubun_SA == "A") sqlText = "SELECT DISTINCT H.MBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
            if (sArg_Gubun_SA == "ALL")
            {
                sqlText = "SELECT DISTINCT H.MBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO " +
                          " UNION ALL SELECT DISTINCT H.MBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_House_Detail(string sArg_Booking_No, string sArg_MBL_No, string sArg_Gubun_SA)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Gubun_SA == "S")
            {
                if (sArg_MBL_No == "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
                if (sArg_MBL_No != "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.MBL_NO = '" + sArg_MBL_No + "' AND H.HBL_NO = O.HBL_NO";
            }

            if (sArg_Gubun_SA == "A")
            {
                if (sArg_MBL_No == "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
                if (sArg_MBL_No != "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.MBL_NO = '" + sArg_MBL_No + "' AND H.HBL_NO = O.HBL_NO";
            }
            if (sArg_Gubun_SA == "ALL")
            {
                if (sArg_MBL_No == "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO " +
                                                 " UNION ALL SELECT DISTINCT H.HBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.HBL_NO = O.HBL_NO";
                if (sArg_MBL_No != "") sqlText = "SELECT DISTINCT H.HBL_NO FROM F_SS_ORDER_SHEET O, F_SS_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.MBL_NO = '" + sArg_MBL_No + "' AND H.HBL_NO = O.HBL_NO " +
                                                 " UNION ALL SELECT DISTINCT H.HBL_NO FROM F_AA_CUSTOMER_B O, F_AA_HOUSE H WHERE O.B_REF_NO = '" + sArg_Booking_No + "' AND H.MBL_NO = '" + sArg_MBL_No + "' AND H.HBL_NO = O.HBL_NO";
            }

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //===== Air Inbound
        public static string save_Booking(Form.frmBookingInput frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3, sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo;
            string sBack_Office = "";

            //=====
            Form.frmBookingInput _frm = frmA as frmBookingInput;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                if (_frm.rad_FCL.Checked == true)
                    sFCL_LCL = "F";
                else
                    sFCL_LCL = "L";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 25)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }


            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //===== Back Offce Data Check [2018.10.10 김철희]
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,         CUST_NAME,       MBL_NO,          HBL_NO,          SHIP_METHOD,     SHIP_TYPE,     CUST_PIC_ID,   CUST_PIC_NAME, CUST_TEL, " +
                                                " CUST_FAX,      CUST_EMAIL,      POL_CODE,        POL_NAME,        POD_CODE,        POD_NAME,        CARRIER_CODE,  CARRIER_NAME,  AGENT_POL_CODE, AGENT_POL_NAME, AGENT_CODE,   AGENT_NAME, " +
                                                " ITEM_CODE,     ITEM_NAME,       BOOKING_NO,      FR_TERM,         PKG_QTY,         PKG_UNIT,        G_WT,          C_WT,          DIMENSION,     CNTR_QTY,        CNTR_SEAL_NO, CARGO_C_TM, " +
                                                " DOCU_C_TM,     UP_CODE,         UP_PLACE,        DOWN_CODE,       DOWN_PLACE,      PICKUP_PLACE,    PICKUP_PIC,    PICKUP_TEL,    PICKUP_TM,     PICKUP_ID,       BRING_ID,     BRING_PLACE, " +
                                                " BRING_PIC,     BRING_TEL,       BRING_MOBILE,       PORT_1_D_CODE, PORT_1_D_NAME,   PORT_1_A_CODE,   PORT_1_A_NAME,   PORT_1_ETD,      PORT_1_ETA,      PORT_2_D_CODE, PORT_2_D_NAME, PORT_2_A_CODE, " +
                                                " PORT_2_A_NAME, PORT_2_ETD,      PORT_2_ETA,      PORT_3_D_CODE,   PORT_3_D_NAME,   PORT_3_A_CODE,   PORT_3_A_NAME, PORT_3_ETD,    PORT_3_ETA,    FINAL_PORT_CODE, FINAL_PORT_NAME, FM_SALES_ID, " +
                                                " FM_SALES_NAME, FM_CS_ID,        FM_CS_NAME,      FM_OP_ID,        FM_OP_NAME,      REMARK_1,        REMARK_2,      REMARK_3,      REMARK_4,      REMARK_5, " +
                                                " BOOKING_DT,    CLOSE_FLAG,      W_ID,            W_DT,            S_ID,            PO_NO,           VESSEL,        VOYAGE,        FLT_NO_1,      FLT_NO_2, " +
                                                " FLT_NO_3,      PORT_1_ETD_TIME, PORT_1_ETA_TIME, PORT_2_ETD_TIME, PORT_2_ETA_TIME, PORT_3_ETD_TIME, PORT_3_ETA_TIME, " +
                                                " FCL_LCL,       CARGO_TYPE,      PROFIT,          DIRECT_BL,       TRUCK_ID,        TRUCK_NAME,      TRUCK_PIC_ID,  TRUCK_PIC_NAME, TRUCK_PIC_MAIL, CLEARANCE_ID,  CLEARANCE_NAME, " +
                                                " INSURANCE_ID,  INSURANCE_NAME,  NEW_NOMI,        COLOAD_CODE,     COLOAD_NAME,     SALES_NO,        DG_CARGO, " +
                                                " BACK_OFFICE,   HBL_NO_TARGET " +
                        " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                //"'" + _frm.cbo_HBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +
                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + sCNTR_Seal_No + "'" + " , " +
                        "'" + sCargo_C_Time + "'" + " , " +

                        "'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Mobile.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_1_ETD + "'" + " , " +
                        "'" + sPort_1_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_2_ETD + "'" + " , " +
                        "'" + sPort_2_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_3_ETD + "'" + " , " +
                        "'" + sPort_3_ETA + "'" + " , " +

                        // 2016 - 07 - 05 김도연 Final Destination 추가
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +
                        "'" + sFLT_1 + "'" + " , " +
                        "'" + sFLT_2 + "'" + " , " +

                        "'" + sFLT_3 + "'" + " , " +
                        "'" + sPort_1_ETD_Time + "'" + " , " +
                        "'" + sPort_1_ETA_Time + "'" + " , " +
                        "'" + sPort_2_ETD_Time + "'" + " , " +
                        "'" + sPort_2_ETA_Time + "'" + " , " +
                        "'" + sPort_3_ETD_Time + "'" + " , " +
                        "'" + sPort_3_ETA_Time + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                         "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + sNew_NOMI + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + ",  " +
                        "'" + sBack_Office + "'" + ",   " +
                        "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + "  " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        //===== Air Inbound (Order Sheet => Booking Data Save)
        public static string save_Booking_Ordersheet(string sb_ref_no, string smbl_no, string shbl_no, string scust_id, string scust_name, string scust_pic_id, string scust_pic_name,
            string scust_tel, string scust_fax, string scust_email, string spo_no, string sclearance_id, string sclearance_name, string sinsurance_id, string sinsurance_name,
            string scarrier_code, string scarrier_name, string scoload_code, string scoload_name, string sfm_sales_id, string sfm_sales_name, string sfm_cs_id, string sfm_cs_name,
            string sagent_pol_code, string sagent_pol_name, string sitem_code, string sitem_name, string spickup_id, string spickup_tel, string spickup_pic, string spickup_place,
            string struck_id, string struck_name, string struck_pic_id, string struck_pic_name, string sfr_term, string spkg_qty, string sg_wt, string sDimension, string sdirect_bl,
            string sport_1_d_code, string sport_1_d_name, string sport_1_a_code, string sport_1_a_name,
            string sport_2_d_code, string sport_2_d_name, string sport_2_a_code, string sport_2_a_name,
            string sport_3_d_code, string sport_3_d_name, string sport_3_a_code, string sport_3_a_name,
            string sflt_no_1, string sflt_no_2, string sflt_no_3, string sport_1_etd, string sport_1_etd_time, string sport_1_eta, string sport_1_eta_time,
            string sport_2_etd, string sport_2_etd_time, string sport_2_eta, string sport_2_eta_time, string sport_3_etd, string sport_3_etd_time, string sport_3_eta, string sport_3_eta_time
            )
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sBack_Office = "";

            //=====         
            sShip_Method = "A";
            sShip_Type = "I";

            sBack_Office = "";

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( " +
                        " Ship_Method, Ship_Type, Back_Office, " +
                        " b_ref_no, mbl_no, hbl_no, cust_id, cust_name, cust_pic_id, cust_pic_name, cust_tel, cust_fax, cust_email, po_no, clearance_id, clearance_name, insurance_id, insurance_name, " +
                        " carrier_code, carrier_name, coload_code, coload_name, fm_sales_id, fm_sales_name, fm_cs_id, fm_cs_name, agent_pol_code, agent_pol_name, item_code, item_name, " +
                        " pickup_id, pickup_tel, pickup_pic, pickup_place, truck_id, truck_name, truck_pic_id, truck_pic_name, fr_term, pkg_qty, g_wt, Dimension, direct_bl, " +
                        " port_1_d_code, port_1_d_name, port_1_a_code, port_1_a_name, port_2_d_code, port_2_d_name, port_2_a_code, port_2_a_name, port_3_d_code, port_3_d_name, port_3_a_code, " +
                        " port_3_a_name, flt_no_1, flt_no_2, flt_no_3, port_1_etd, port_1_etd_time, port_1_eta, port_1_eta_time, port_2_etd, port_2_etd_time, port_2_eta, port_2_eta_time, " +
                        " port_3_etd, port_3_etd_time, port_3_eta, port_3_eta_time, " +
                        " BOOKING_DT, CLOSE_FLAG, W_ID, W_DT" +
                        " ) VALUES ( " +

                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + sBack_Office + "'" + " , " +
                        "'" + sb_ref_no + "'" + " , " +
                        "'" + smbl_no + "'" + " , " +
                        "'" + shbl_no + "'" + " , " +
                        "'" + scust_id + "'" + " , " +
                        "'" + scust_name + "'" + " , " +
                        "'" + scust_pic_id + "'" + " , " +
                        "'" + scust_pic_name + "'" + " , " +
                        "'" + scust_tel + "'" + " , " +
                        "'" + scust_fax + "'" + " , " +
                        "'" + scust_email + "'" + " , " +
                        "'" + spo_no + "'" + " , " +
                        "'" + sclearance_id + "'" + " , " +
                        "'" + sclearance_name + "'" + " , " +
                        "'" + sinsurance_id + "'" + " , " +
                        "'" + sinsurance_name + "'" + " , " +
                        "'" + scarrier_code + "'" + " , " +
                        "'" + scarrier_name + "'" + " , " +
                        "'" + scoload_code + "'" + " , " +
                        "'" + scoload_name + "'" + " , " +
                        "'" + sfm_sales_id + "'" + " , " +
                        "'" + sfm_sales_name + "'" + " , " +
                        "'" + sfm_cs_id + "'" + " , " +
                        "'" + sfm_cs_name + "'" + " , " +
                        "'" + sagent_pol_code + "'" + " , " +
                        "'" + sagent_pol_name + "'" + " , " +
                        "'" + sitem_code + "'" + " , " +
                        "'" + sitem_name + "'" + " , " +
                        "'" + spickup_id + "'" + " , " +
                        "'" + spickup_tel + "'" + " , " +
                        "'" + spickup_pic + "'" + " , " +
                        "'" + spickup_place + "'" + " , " +
                        "'" + struck_id + "'" + " , " +
                        "'" + struck_name + "'" + " , " +
                        "'" + struck_pic_id + "'" + " , " +
                        "'" + struck_pic_name + "'" + " , " +
                        "'" + sfr_term + "'" + " , " +
                        "'" + spkg_qty + "'" + " , " +
                        "'" + sg_wt + "'" + " , " +
                        "'" + sDimension + "'" + " , " +
                        "'" + sdirect_bl + "'" + " , " +
                        "'" + sport_1_d_code + "'" + " , " +
                        "'" + sport_1_d_name + "'" + " , " +
                        "'" + sport_1_a_code + "'" + " , " +
                        "'" + sport_1_a_name + "'" + " , " +
                        "'" + sport_2_d_code + "'" + " , " +
                        "'" + sport_2_d_name + "'" + " , " +
                        "'" + sport_2_a_code + "'" + " , " +
                        "'" + sport_2_a_name + "'" + " , " +
                        "'" + sport_3_d_code + "'" + " , " +
                        "'" + sport_3_d_name + "'" + " , " +
                        "'" + sport_3_a_code + "'" + " , " +
                        "'" + sport_3_a_name + "'" + " , " +
                        "'" + sflt_no_1 + "'" + " , " +
                        "'" + sflt_no_2 + "'" + " , " +
                        "'" + sflt_no_3 + "'" + " , " +
                        "'" + sport_1_etd + "'" + " , " +
                        "'" + sport_1_etd_time + "'" + " , " +
                        "'" + sport_1_eta + "'" + " , " +
                        "'" + sport_1_eta_time + "'" + " , " +
                        "'" + sport_2_etd + "'" + " , " +
                        "'" + sport_2_etd_time + "'" + " , " +
                        "'" + sport_2_eta + "'" + " , " +
                        "'" + sport_2_eta_time + "'" + " , " +
                        "'" + sport_3_etd + "'" + " , " +
                        "'" + sport_3_etd_time + "'" + " , " +
                        "'" + sport_3_eta + "'" + " , " +
                        "'" + sport_3_eta_time + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'N'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + "  " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        //===== Air Inbound (Order Sheet => Booking Data Update)
        public static string update_Booking_Ordersheet(string sb_ref_no, string smbl_no, string shbl_no, string scust_id, string scust_name, string scust_pic_id, string scust_pic_name,
            string scust_tel, string scust_fax, string scust_email, string spo_no, string sclearance_id, string sclearance_name, string sinsurance_id, string sinsurance_name,
            string scarrier_code, string scarrier_name, string scoload_code, string scoload_name, string sfm_sales_id, string sfm_sales_name, string sfm_cs_id, string sfm_cs_name,
            string sagent_pol_code, string sagent_pol_name, string sitem_code, string sitem_name, string spickup_id, string spickup_tel, string spickup_pic, string spickup_place,
            string struck_id, string struck_name, string struck_pic_id, string struck_pic_name, string sfr_term, string spkg_qty, string sg_wt, string sDimension, string sdirect_bl,
            string sport_1_d_code, string sport_1_d_name, string sport_1_a_code, string sport_1_a_name,
            string sport_2_d_code, string sport_2_d_name, string sport_2_a_code, string sport_2_a_name,
            string sport_3_d_code, string sport_3_d_name, string sport_3_a_code, string sport_3_a_name,
            string sflt_no_1, string sflt_no_2, string sflt_no_3, string sport_1_etd, string sport_1_etd_time, string sport_1_eta, string sport_1_eta_time,
            string sport_2_etd, string sport_2_etd_time, string sport_2_eta, string sport_2_eta_time, string sport_3_etd, string sport_3_etd_time, string sport_3_eta, string sport_3_eta_time
            )
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sBack_Office = "";

            //=====         
            sShip_Method = "A";
            sShip_Type = "I";

            sBack_Office = "";

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                        " Ship_Method       = " + "'" + sShip_Method + "'" + " , " +
                        " Ship_Type       = " + "'" + sShip_Type + "'" + " , " +
                        " Back_Office       = " + "'" + sBack_Office + "'" + " , " +
                        " mbl_no       = " + "'" + smbl_no + "'" + " , " +
                        " hbl_no       = " + "'" + shbl_no + "'" + " , " +
                        " cust_id       = " + "'" + scust_id + "'" + " , " +
                        " cust_name       = " + "'" + scust_name + "'" + " , " +
                        " cust_pic_id       = " + "'" + scust_pic_id + "'" + " , " +
                        " cust_pic_name       = " + "'" + scust_pic_name + "'" + " , " +
                        " cust_tel       = " + "'" + scust_tel + "'" + " , " +
                        " cust_fax       = " + "'" + scust_fax + "'" + " , " +
                        " cust_email       = " + "'" + scust_email + "'" + " , " +
                        " po_no       = " + "'" + spo_no + "'" + " , " +
                        " clearance_id       = " + "'" + sclearance_id + "'" + " , " +
                        " clearance_name       = " + "'" + sclearance_name + "'" + " , " +
                        " insurance_id       = " + "'" + sinsurance_id + "'" + " , " +
                        " insurance_name       = " + "'" + sinsurance_name + "'" + " , " +
                        " carrier_code       = " + "'" + scarrier_code + "'" + " , " +
                        " carrier_name       = " + "'" + scarrier_name + "'" + " , " +
                        " coload_code       = " + "'" + scoload_code + "'" + " , " +
                        " coload_name       = " + "'" + scoload_name + "'" + " , " +
                        " fm_sales_id       = " + "'" + sfm_sales_id + "'" + " , " +
                        " fm_sales_name       = " + "'" + sfm_sales_name + "'" + " , " +
                        " fm_cs_id       = " + "'" + sfm_cs_id + "'" + " , " +
                        " fm_cs_name       = " + "'" + sfm_cs_name + "'" + " , " +
                        " agent_pol_code       = " + "'" + sagent_pol_code + "'" + " , " +
                        " agent_pol_name       = " + "'" + sagent_pol_name + "'" + " , " +
                        " item_code       = " + "'" + sitem_code + "'" + " , " +
                        " item_name       = " + "'" + sitem_name + "'" + " , " +
                        " pickup_id       = " + "'" + spickup_id + "'" + " , " +
                        " pickup_tel       = " + "'" + spickup_tel + "'" + " , " +
                        " pickup_pic       = " + "'" + spickup_pic + "'" + " , " +
                        " pickup_place       = " + "'" + spickup_place + "'" + " , " +
                        " truck_id       = " + "'" + struck_id + "'" + " , " +
                        " truck_name       = " + "'" + struck_name + "'" + " , " +
                        " truck_pic_id       = " + "'" + struck_pic_id + "'" + " , " +
                        " truck_pic_name       = " + "'" + struck_pic_name + "'" + " , " +
                        " fr_term       = " + "'" + sfr_term + "'" + " , " +
                        " pkg_qty       = " + "'" + spkg_qty + "'" + " , " +
                        " g_wt       = " + "'" + sg_wt + "'" + " , " +
                        " Dimension       = " + "'" + sDimension + "'" + " , " +
                        " direct_bl       = " + "'" + sdirect_bl + "'" + " , " +
                        " port_1_d_code       = " + "'" + sport_1_d_code + "'" + " , " +
                        " port_1_d_name       = " + "'" + sport_1_d_name + "'" + " , " +
                        " port_1_a_code       = " + "'" + sport_1_a_code + "'" + " , " +
                        " port_1_a_name       = " + "'" + sport_1_a_name + "'" + " , " +
                        " port_2_d_code       = " + "'" + sport_2_d_code + "'" + " , " +
                        " port_2_d_name       = " + "'" + sport_2_d_name + "'" + " , " +
                        " port_2_a_code       = " + "'" + sport_2_a_code + "'" + " , " +
                        " port_2_a_name       = " + "'" + sport_2_a_name + "'" + " , " +
                        " port_3_d_code       = " + "'" + sport_3_d_code + "'" + " , " +
                        " port_3_d_name       = " + "'" + sport_3_d_name + "'" + " , " +
                        " port_3_a_code       = " + "'" + sport_3_a_code + "'" + " , " +
                        " port_3_a_name       = " + "'" + sport_3_a_name + "'" + " , " +
                        " flt_no_1       = " + "'" + sflt_no_1 + "'" + " , " +
                        " flt_no_2       = " + "'" + sflt_no_2 + "'" + " , " +
                        " flt_no_3       = " + "'" + sflt_no_3 + "'" + " , " +
                        " port_1_etd       = " + "'" + sport_1_etd + "'" + " , " +
                        " port_1_etd_time       = " + "'" + sport_1_etd_time + "'" + " , " +
                        " port_1_eta       = " + "'" + sport_1_eta + "'" + " , " +
                        " port_1_eta_time       = " + "'" + sport_1_eta_time + "'" + " , " +
                        " port_2_etd       = " + "'" + sport_2_etd + "'" + " , " +
                        " port_2_etd_time       = " + "'" + sport_2_etd_time + "'" + " , " +
                        " port_2_eta       = " + "'" + sport_2_eta + "'" + " , " +
                        " port_2_eta_time       = " + "'" + sport_2_eta_time + "'" + " , " +
                        " port_3_etd       = " + "'" + sport_3_etd + "'" + " , " +
                        " port_3_etd_time       = " + "'" + sport_3_etd_time + "'" + " , " +
                        " port_3_eta       = " + "'" + sport_3_eta + "'" + " , " +
                        " port_3_eta_time       = " + "'" + sport_3_eta_time + "'" + " , " +
                        " BOOKING_DT       = " + "'" + Common.comVarUserDate + "'" + " , " +
                        " CLOSE_FLAG       = " + "'N'" + " , " +
                        " W_ID       = " + "'" + Common.comVarUserID + "'" + " , " +
                        " W_DT       = " + "'" + Common.comVarUserDate + "'" + "  " +
                        " WHERE " +
                        " B_REF_NO        = " + "'" + sb_ref_no + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string save_Booking(Form.frmBookingInput_SI frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3, sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL = "", sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo, sSwitch_BL;
            string sBack_Office = "", sDli_ETA = "";

            //=====
            Form.frmBookingInput_SI _frm = frmA as frmBookingInput_SI;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            //=====
            sTemp = _frm.dtm_Dli_ETA.Text.Trim();
            sDli_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //=====
            if (_frm.chk_Switch_BL.Checked == true)
                sSwitch_BL = "Y";
            else
                sSwitch_BL = "";

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                //if (_frm.rad_FCL.Checked == true)
                //    sFCL_LCL = "F";
                //else
                //    sFCL_LCL = "L";

                //=====
                if (_frm.cbo_Fcl_Lcl.Text.Trim() == "FCL")
                    sFCL_LCL = "F";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "LCL")
                    sFCL_LCL = "L";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "CONSOL")
                    sFCL_LCL = "C";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "BULK")
                    sFCL_LCL = "B";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 25)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }


            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //===== Back Offce Data Check [2018.10.10 김철희]
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            string multihbl = "0";
            if (_frm.chk_hbl.Checked)
            {
                multihbl = "1";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,         CUST_NAME,       MBL_NO,          HBL_NO,          SHIP_METHOD,     SHIP_TYPE,     CUST_PIC_ID,   CUST_PIC_NAME, CUST_TEL, " +
                                                " CUST_FAX,      CUST_EMAIL,      POL_CODE,        POL_NAME,        POD_CODE,        POD_NAME,        CARRIER_CODE,  CARRIER_NAME,  AGENT_POL_CODE, AGENT_POL_NAME, AGENT_CODE,   AGENT_NAME, " +
                                                " ITEM_CODE,     ITEM_NAME,       BOOKING_NO,      FR_TERM,         PKG_QTY,         PKG_UNIT,        G_WT,          C_WT,          DIMENSION,     CNTR_QTY,        CNTR_SEAL_NO, CARGO_C_TM, " +
                                                " DOCU_C_TM,     UP_CODE,         UP_PLACE,        DOWN_CODE,       DOWN_PLACE,      PICKUP_PLACE,    PICKUP_PIC,    PICKUP_TEL,    PICKUP_TM,     PICKUP_ID,       BRING_ID,     BRING_PLACE, " +
                                                " BRING_PIC,     BRING_TEL,       PORT_1_D_CODE, PORT_1_D_NAME,   PORT_1_A_CODE,   PORT_1_A_NAME,   PORT_1_ETD,      PORT_1_ETA,      PORT_2_D_CODE, PORT_2_D_NAME, PORT_2_A_CODE, " +
                                                " PORT_2_A_NAME, PORT_2_ETD,      PORT_2_ETA,      PORT_3_D_CODE,   PORT_3_D_NAME,   PORT_3_A_CODE,   PORT_3_A_NAME, PORT_3_ETD,    PORT_3_ETA,    FINAL_PORT_CODE, FINAL_PORT_NAME, FM_SALES_ID, " +
                                                " FM_SALES_NAME, FM_CS_ID,        FM_CS_NAME,      FM_OP_ID,        FM_OP_NAME,      REMARK_1,        REMARK_2,      REMARK_3,      REMARK_4,      REMARK_5, " +
                                                " BOOKING_DT,    CLOSE_FLAG,      W_ID,            W_DT,            S_ID,            PO_NO,           VESSEL,        VOYAGE,        FLT_NO_1,      FLT_NO_2, " +
                                                " FLT_NO_3,      PORT_1_ETD_TIME, PORT_1_ETA_TIME, PORT_2_ETD_TIME, PORT_2_ETA_TIME, PORT_3_ETD_TIME, PORT_3_ETA_TIME, " +
                                                " FCL_LCL,       CARGO_TYPE,      PROFIT,          DIRECT_BL,       TRUCK_ID,        TRUCK_NAME,      TRUCK_PIC_ID,  TRUCK_PIC_NAME, TRUCK_PIC_MAIL, CLEARANCE_ID,  CLEARANCE_NAME, " +
                                                " INSURANCE_ID,  INSURANCE_NAME,  NEW_NOMI,        COLOAD_CODE,     COLOAD_NAME,     SALES_NO,        DG_CARGO, " +
                                                " BACK_OFFICE,   HBL_NO_TARGET,   DELIVERY_PORT_CODE,               DELIVERY_PORT_NAME,               DLI_ETA,       SWITCH_BL,     INBOUND_SHPR_CODE,   INBOUND_SHPR_NAME " +
                        " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                //"'" + _frm.cbo_HBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +
                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + sCNTR_Seal_No + "'" + " , " +
                        "'" + sCargo_C_Time + "'" + " , " +

                        "'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_1_ETD + "'" + " , " +
                        "'" + sPort_1_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_2_ETD + "'" + " , " +
                        "'" + sPort_2_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + sPort_3_ETD + "'" + " , " +
                        "'" + sPort_3_ETA + "'" + " , " +

                        // 2016 - 07 - 05 김도연 Final Destination 추가
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +
                        "'" + sFLT_1 + "'" + " , " +
                        "'" + sFLT_2 + "'" + " , " +

                        "'" + sFLT_3 + "'" + " , " +
                        "'" + sPort_1_ETD_Time + "'" + " , " +
                        "'" + sPort_1_ETA_Time + "'" + " , " +
                        "'" + sPort_2_ETD_Time + "'" + " , " +
                        "'" + sPort_2_ETA_Time + "'" + " , " +
                        "'" + sPort_3_ETD_Time + "'" + " , " +
                        "'" + sPort_3_ETA_Time + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + sNew_NOMI + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + ",  " +
                        "'" + sBack_Office + "'" + ",   " +
                        "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Dli_Port_Code.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Dli_Port_Name.Text.Trim() + "'" + " , " +
                        "'" + sDli_ETA + "'" + ",   " +
                        "'" + sSwitch_BL + "'" + ",   " +
                        "'" + _frm.pop_Shipper_ID.Text.Trim() + "'" + " , " +
                        "'" + multihbl + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string save_Booking_SO(Form.frmBookingInput_SO frmA, string sArg_Booking_No, string sArg_MBL_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sDli_ETA;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sDG_Cargo;
            string sBack_Office = "";

            //=====
            Form.frmBookingInput_SO _frm = frmA as frmBookingInput_SO;

            sShip_Method = "S";
            sShip_Type = "O";

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Dli_ETA.Text.Trim();
            sDli_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            sVessel = _frm.txt_Vessel.Text.Trim();
            sVoyage = _frm.txt_Voyage.Text.Trim();

            if (_frm.rad_FCL.Checked == true)
                sFCL_LCL = "F";
            else
                sFCL_LCL = "L";

            sCargoType = _frm.cbo_CargoType.Text;

            sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
            if (sCNTR_QTY != "")
            {
                if (sCNTR_QTY.Length > 25)
                    sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
            }

            sBooking_No = _frm.txt_Booking_No.Text.Trim();

            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }


            string multihbl = "0";
            if (_frm.chk_hbl.Checked)
            {
                multihbl = "1";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,             CUST_NAME,          MBL_NO,          HBL_NO,         " +
                                                " SHIP_METHOD,   SHIP_TYPE,           CUST_PIC_ID,        CUST_PIC_NAME,   CUST_TEL,       " +
                                                " CUST_FAX,      CUST_EMAIL,          POL_CODE,           POL_NAME,        POD_CODE,       " +
                                                " POD_NAME,      DELIVERY_PORT_CODE,  DELIVERY_PORT_NAME, CARRIER_CODE,    CARRIER_NAME,   " +
                                                " AGENT_CODE,    AGENT_NAME,          ITEM_CODE,          ITEM_NAME,       BOOKING_NO,     " +
                                                " FR_M_TERM,     FR_TERM,       PKG_QTY,             PKG_UNIT,           G_WT,            DIMENSION,      " +
                                                " CNTR_QTY,      CARGO_C_TM,          DOCU_C_TM,          UP_CODE,         UP_PLACE,       " +
                                                " DOWN_CODE,     DOWN_PLACE,          PICKUP_PLACE,       PICKUP_PIC,      PICKUP_TEL,     " +
                                                " PICKUP_TM,     PICKUP_ID,           BRING_ID,           BRING_PLACE,     BRING_PIC,      " +
                                                " BRING_TEL,     PORT_1_ETD,          PORT_1_ETA,         DLI_ETA,         FM_SALES_ID,     FM_SALES_NAME,  " +
                                                " FM_CS_ID,      FM_CS_NAME,          FM_OP_ID,           FM_OP_NAME,      REMARK_1,       " +
                                                " REMARK_2,      REMARK_3,            REMARK_4,           REMARK_5,        BOOKING_DT,     " +
                                                " CLOSE_FLAG,    W_ID,                W_DT,               S_ID,            PO_NO,          " +
                                                " VESSEL,        VOYAGE,              FCL_LCL,            CARGO_TYPE,      PROFIT,         " +
                                                " DIRECT_BL,     TRUCK_ID,            TRUCK_NAME,         TRUCK_PIC_ID,    TRUCK_PIC_NAME,  TRUCK_PIC_MAIL, TRUCK_PIC_CELL_PHONE," +
                                                " CLEARANCE_ID,  CLEARANCE_NAME,      INSURANCE_ID,       INSURANCE_NAME,  COLOAD_CODE,    " +
                                                " COLOAD_NAME,   SALES_NO,            DG_CARGO,           CNEE_CODE,       CNEE_NAME,      " +
                                                " INV_NO,        WORK_LIST,           CUST_H_ID,          CUST_H_NAME,                     " +
                                                " BACK_OFFICE,   HBL_NO_TARGET , inbound_shpr_name" +

                        " ) VALUES ( " +

                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + sArg_MBL_No + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +

                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Dli_Port_Code.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Dli_Port_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +

                        "'" + _frm.cbo_M_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +

                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + sCargo_C_Time + "'" + " , " +
                        "'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                        "'" + sPort_1_ETD + "'" + " , " +
                        "'" + sPort_1_ETA + "'" + " , " +
                        "'" + sDli_ETA + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.mom_Remark2.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +

                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Mobile.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + " , " +
                        "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Work_List.Text + "'" + " , " +
                        "'" + _frm.pop_Customs_Office.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Customs_Office.Text.Trim() + "'" + " ,  " +

                        "'" + sBack_Office + "'" + ",   " +
                        "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + " , " +
                        "'" + multihbl + "'" + "   " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }
        public static string save_Booking_Log(string sB_Ref_No)
        {
            string sqlText = "";

            sqlText = "INSERT INTO F_OM_BOOKING_LOG SELECT * FROM F_OM_BOOKING WHERE B_REF_NO= " + "'" + sB_Ref_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Booking_AO(Form.frmBookingInput_AO frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null, sBack_Office = "";

            //=====
            string sShip_Method = "", sShip_Type = "", sTemp = "", sCargo_C_Time = "", sDOCU_C_Time = "", sPICKUP_Time = "";
            string sDirect_BL = "", sItem_Name = "", sDG_Cargo = "", sOriginal_Doc_Pickup = "";

            //=====
            Form.frmBookingInput_AO _frm = frmA as frmBookingInput_AO;

            sShip_Method = "A";
            sShip_Type = "O";

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            //===== 운송모드에 따른 초기화 설정 
            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            if (_frm.chk_DG_Cargo.Checked == true)
            {
                sDG_Cargo = "Y";
            }
            else
            {
                sDG_Cargo = "";
            }

            if (_frm.chk_Origin_Doc_Pickup.Checked == true)
            {
                sOriginal_Doc_Pickup = "Y";
            }
            else
            {
                sOriginal_Doc_Pickup = "N";
            }

            //===== Back Office Data 추가 [2018.10.11 김철희]
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,          CUST_ID,          CUST_NAME,            MBL_NO,            HBL_NO,          " +
                                                " SHIP_METHOD,       SHIP_TYPE,        CUST_PIC_ID,          CUST_PIC_NAME,     CUST_TEL,        " +
                                                " CUST_FAX,          CUST_EMAIL,       DIRECT_BL,            POL_CODE,          POL_NAME,        " +
                                                " POD_CODE,          POD_NAME,         CARRIER_CODE,         CARRIER_NAME,      COLOAD_CODE,     CONSOL_CHECK,  " +
                                                " COLOAD_NAME,       AGENT_CODE,       AGENT_NAME,           ITEM_CODE,         ITEM_NAME,       " +
                                                " FR_TERM,           PKG_QTY,          PKG_UNIT,             G_WT,              C_WT,            " +
                                                " DIMENSION,         CARGO_C_TM,       DOCU_C_TM,            UP_CODE,           UP_PLACE,        " +
                                                " DOWN_CODE,         DOWN_PLACE,       PICKUP_ID,            PICKUP_PLACE,      PICKUP_PIC,      " +
                                                " PICKUP_TEL,        PICKUP_MOBILE,       PICKUP_TM,        BRING_ID,             BRING_PLACE,       BRING_PIC,       " +
                                                " BRING_TEL,         TRUCK_ID,         TRUCK_NAME,           TRUCK_PIC_ID,      TRUCK_PIC_NAME,  TRUCK_PIC_MAIL, " +
                                                " PACKING_ID,        PACKING_NAME,     ORIGINAL_DOC_PICKUP,  CLEARANCE_ID,      CLEARANCE_NAME,    INSURANCE_ID,    " +
                                                " INSURANCE_NAME,    PORT_1_D_CODE,    PORT_1_D_NAME,        PORT_1_A_CODE,     PORT_1_A_NAME,   " +
                                                " PORT_1_ETD,        PORT_1_ETA,       PORT_2_D_CODE,        PORT_2_D_NAME,     PORT_2_A_CODE,   " +
                                                " PORT_2_A_NAME,     PORT_2_ETD,       PORT_2_ETA,           PORT_3_D_CODE,     PORT_3_D_NAME,   " +
                                                " PORT_3_A_CODE,     PORT_3_A_NAME,    PORT_3_ETD,           PORT_3_ETA,        FINAL_PORT_CODE, " +
                                                " FINAL_PORT_NAME,   FM_SALES_ID,      FM_SALES_NAME,        FM_CS_ID,          FM_CS_NAME,      " +
                                                " FM_OP_ID,          FM_OP_NAME,       REMARK_1,             REMARK_2,          REMARK_3,        " +
                                                " REMARK_4,          REMARK_5,         BOOKING_DT,           CLOSE_FLAG,        W_ID,            " +
                                                " W_DT,              S_ID,             FLT_NO_1,             FLT_NO_2,          FLT_NO_3,        " +
                                                " PORT_1_ETD_TIME,   PORT_1_ETA_TIME,  PORT_2_ETD_TIME,      PORT_2_ETA_TIME,   PORT_3_ETD_TIME, " +
                                                " PORT_3_ETA_TIME,   PROFIT,           SALES_NO,             DG_CARGO,          CNEE_CODE,       " +
                                                " CNEE_NAME, " +
                                                " BACK_OFFICE,       HBL_NO_TARGET  " +
                        " ) VALUES ( " +

                        "'" + sArg_Booking_No.Trim() + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No.Trim() + "'" + " , " +

                        "'" + sShip_Method.Trim() + "'" + " , " +
                        "'" + sShip_Type.Trim() + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +

                        "'" + _frm.cbo_Consol_Check.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_CoLoad_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +

                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +

                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + sCargo_C_Time + "'" + " , " +
                        "'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Mobile.Text.Trim() + "'" + " , " +
                        "'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +

                        //"'" + _frm.pop_Packing.Text.Trim() + "'" + " , " +
                //"'" + _frm.txt_Packing.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                        "'" + _frm.cbo_Packing.Text.Trim() + "'" + " , " +

                        "'" + sOriginal_Doc_Pickup.Trim() + "'" + " , " +

                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.mom_Remark.Text.Trim() + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag.Trim() + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_Port_1_FLTNo.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_FLTNo.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_FLTNo.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_1_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Port_1_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Port_2_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Port_2_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Port_3_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +

                        "'" + _frm.txt_Port_3_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo.Trim() + "'" + " , " +
                        "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + ",  " +

                        "'" + sBack_Office + "'" + ",   " +
                        "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + "  " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string copy_Booking(Form.frmBookingInput frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3, sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo;

            //=====
            Form.frmBookingInput _frm = frmA as frmBookingInput;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                if (_frm.rad_FCL.Checked == true)
                    sFCL_LCL = "F";
                else
                    sFCL_LCL = "L";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 25)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }


            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,         CUST_NAME,       MBL_NO,          HBL_NO,          SHIP_METHOD,     SHIP_TYPE,     CUST_PIC_ID,   CUST_PIC_NAME, CUST_TEL, " +
                                                " CUST_FAX,      CUST_EMAIL,      POL_CODE,        POL_NAME,        POD_CODE,        POD_NAME,        CARRIER_CODE,  CARRIER_NAME,  AGENT_POL_CODE, AGENT_POL_NAME, AGENT_CODE,   AGENT_NAME, " +
                                                " ITEM_CODE,     ITEM_NAME,       BOOKING_NO,      FR_TERM,         PKG_QTY,         PKG_UNIT,        G_WT,          C_WT,          DIMENSION,     CNTR_QTY,        CNTR_SEAL_NO, CARGO_C_TM, " +
                                                " DOCU_C_TM,     UP_CODE,         UP_PLACE,        DOWN_CODE,       DOWN_PLACE,      PICKUP_PLACE,    PICKUP_PIC,    PICKUP_TEL,    PICKUP_TM,     PICKUP_ID,       BRING_ID,     BRING_PLACE, " +
                                                " BRING_PIC,     BRING_TEL,       BRING_MOBILE,    PORT_1_D_CODE, PORT_1_D_NAME,   PORT_1_A_CODE,   PORT_1_A_NAME,   PORT_1_ETD,      PORT_1_ETA,      PORT_2_D_CODE, PORT_2_D_NAME, PORT_2_A_CODE, " +
                                                " PORT_2_A_NAME, PORT_2_ETD,      PORT_2_ETA,      PORT_3_D_CODE,   PORT_3_D_NAME,   PORT_3_A_CODE,   PORT_3_A_NAME, PORT_3_ETD,    PORT_3_ETA,    FINAL_PORT_CODE, FINAL_PORT_NAME, FM_SALES_ID, " +
                                                " FM_SALES_NAME, FM_CS_ID,        FM_CS_NAME,      FM_OP_ID,        FM_OP_NAME,      REMARK_1,        REMARK_2,      REMARK_3,      REMARK_4,      REMARK_5, " +
                                                " BOOKING_DT,    CLOSE_FLAG,      W_ID,            W_DT,            S_ID,            PO_NO,           VESSEL,        VOYAGE,        FLT_NO_1,      FLT_NO_2, " +
                                                " FLT_NO_3,      PORT_1_ETD_TIME, PORT_1_ETA_TIME, PORT_2_ETD_TIME, PORT_2_ETA_TIME, PORT_3_ETD_TIME, PORT_3_ETA_TIME, " +
                                                " FCL_LCL,       CARGO_TYPE,      PROFIT,          DIRECT_BL,       TRUCK_ID,        TRUCK_NAME,      TRUCK_PIC_ID,  TRUCK_PIC_NAME, CLEARANCE_ID,  CLEARANCE_NAME, " +
                                                " INSURANCE_ID,  INSURANCE_NAME,  NEW_NOMI,        COLOAD_CODE,     COLOAD_NAME,     SALES_NO,        DG_CARGO " +
                        " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                //"'" + _frm.cbo_HBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +
                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + sCNTR_Seal_No + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sCargo_C_Time + "'" + " , " +

                        //"'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                //"'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Mobile.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_1_ETD + "'" + " , " +
                //"'" + sPort_1_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_2_ETD + "'" + " , " +
                //"'" + sPort_2_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_3_ETD + "'" + " , " +
                //"'" + sPort_3_ETA + "'" + " , " +

                        // 2016 - 07 - 05 김도연 Final Destination 추가
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +
                        "'" + sFLT_1 + "'" + " , " +
                        "'" + sFLT_2 + "'" + " , " +

                        "'" + sFLT_3 + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_1_ETD_Time + "'" + " , " +
                //"'" + sPort_1_ETA_Time + "'" + " , " +
                //"'" + sPort_2_ETD_Time + "'" + " , " +
                //"'" + sPort_2_ETA_Time + "'" + " , " +
                //"'" + sPort_3_ETD_Time + "'" + " , " +
                //"'" + sPort_3_ETA_Time + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + sNew_NOMI + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string copy_Booking_SI(Form.frmBookingInput_SI frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3, sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo;

            //=====
            Form.frmBookingInput_SI _frm = frmA as frmBookingInput_SI;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                if (_frm.rad_FCL.Checked == true)
                    sFCL_LCL = "F";
                else
                    sFCL_LCL = "L";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 25)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }


            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,         CUST_NAME,       MBL_NO,          HBL_NO,          SHIP_METHOD,     SHIP_TYPE,     CUST_PIC_ID,   CUST_PIC_NAME, CUST_TEL, " +
                                                " CUST_FAX,      CUST_EMAIL,      POL_CODE,        POL_NAME,        POD_CODE,        POD_NAME,        CARRIER_CODE,  CARRIER_NAME,  AGENT_POL_CODE, AGENT_POL_NAME, AGENT_CODE,   AGENT_NAME, " +
                                                " ITEM_CODE,     ITEM_NAME,       BOOKING_NO,      FR_TERM,         PKG_QTY,         PKG_UNIT,        G_WT,          C_WT,          DIMENSION,     CNTR_QTY,        CNTR_SEAL_NO, CARGO_C_TM, " +
                                                " DOCU_C_TM,     UP_CODE,         UP_PLACE,        DOWN_CODE,       DOWN_PLACE,      PICKUP_PLACE,    PICKUP_PIC,    PICKUP_TEL,    PICKUP_TM,     PICKUP_ID,       BRING_ID,     BRING_PLACE, " +
                                                " BRING_PIC,     BRING_TEL,       PORT_1_D_CODE, PORT_1_D_NAME,   PORT_1_A_CODE,   PORT_1_A_NAME,   PORT_1_ETD,      PORT_1_ETA,      PORT_2_D_CODE, PORT_2_D_NAME, PORT_2_A_CODE, " +
                                                " PORT_2_A_NAME, PORT_2_ETD,      PORT_2_ETA,      PORT_3_D_CODE,   PORT_3_D_NAME,   PORT_3_A_CODE,   PORT_3_A_NAME, PORT_3_ETD,    PORT_3_ETA,    FINAL_PORT_CODE, FINAL_PORT_NAME, FM_SALES_ID, " +
                                                " FM_SALES_NAME, FM_CS_ID,        FM_CS_NAME,      FM_OP_ID,        FM_OP_NAME,      REMARK_1,        REMARK_2,      REMARK_3,      REMARK_4,      REMARK_5, " +
                                                " BOOKING_DT,    CLOSE_FLAG,      W_ID,            W_DT,            S_ID,            PO_NO,           VESSEL,        VOYAGE,        FLT_NO_1,      FLT_NO_2, " +
                                                " FLT_NO_3,      PORT_1_ETD_TIME, PORT_1_ETA_TIME, PORT_2_ETD_TIME, PORT_2_ETA_TIME, PORT_3_ETD_TIME, PORT_3_ETA_TIME, " +
                                                " FCL_LCL,       CARGO_TYPE,      PROFIT,          DIRECT_BL,       TRUCK_ID,        TRUCK_NAME,      TRUCK_PIC_ID,  TRUCK_PIC_NAME, CLEARANCE_ID,  CLEARANCE_NAME, " +
                                                " INSURANCE_ID,  INSURANCE_NAME,  NEW_NOMI,        COLOAD_CODE,     COLOAD_NAME,     SALES_NO,        DG_CARGO,      INBOUND_SHPR_CODE,            INBOUND_SHPR_NAME " +
                        " ) VALUES ( " +
                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                //"'" + _frm.cbo_HBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +
                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + sCNTR_Seal_No + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sCargo_C_Time + "'" + " , " +

                        //"'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                //"'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_1_ETD + "'" + " , " +
                //"'" + sPort_1_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_2_ETD + "'" + " , " +
                //"'" + sPort_2_ETA + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_3_ETD + "'" + " , " +
                //"'" + sPort_3_ETA + "'" + " , " +

                        // 2016 - 07 - 05 김도연 Final Destination 추가
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +
                        "'" + sFLT_1 + "'" + " , " +
                        "'" + sFLT_2 + "'" + " , " +

                        "'" + sFLT_3 + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_1_ETD_Time + "'" + " , " +
                //"'" + sPort_1_ETA_Time + "'" + " , " +
                //"'" + sPort_2_ETD_Time + "'" + " , " +
                //"'" + sPort_2_ETA_Time + "'" + " , " +
                //"'" + sPort_3_ETD_Time + "'" + " , " +
                //"'" + sPort_3_ETA_Time + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + sNew_NOMI + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + ",  " +
                        "'" + _frm.pop_Shipper_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Shipper_Name.Text.Trim() + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string copy_Booking_SO(Form.frmBookingInput_SO frmA, string sArg_Booking_No, string sArg_MBL_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sDli_ETA;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sDG_Cargo;

            //=====
            Form.frmBookingInput_SO _frm = frmA as frmBookingInput_SO;

            sShip_Method = "S";
            sShip_Type = "O";

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Dli_ETA.Text.Trim();
            sDli_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            sVessel = _frm.txt_Vessel.Text.Trim();
            sVoyage = _frm.txt_Voyage.Text.Trim();

            if (_frm.rad_FCL.Checked == true)
                sFCL_LCL = "F";
            else
                sFCL_LCL = "L";

            sCargoType = _frm.cbo_CargoType.Text;

            sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
            if (sCNTR_QTY != "")
            {
                if (sCNTR_QTY.Length > 25)
                    sCNTR_QTY = sCNTR_QTY.Substring(1, 25).Trim();
            }

            sBooking_No = _frm.txt_Booking_No.Text.Trim();

            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            // 2016-09-22 COPY MODE 삭제 ( Form으로 옮김 )
            sPO_No = _frm.txt_PO_No.Text.Trim();
            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,      CUST_ID,             CUST_NAME,          MBL_NO,          HBL_NO,         " +
                                                " SHIP_METHOD,   SHIP_TYPE,           CUST_PIC_ID,        CUST_PIC_NAME,   CUST_TEL,       " +
                                                " CUST_FAX,      CUST_EMAIL,          POL_CODE,           POL_NAME,        POD_CODE,       " +
                                                " POD_NAME,      DELIVERY_PORT_CODE,  DELIVERY_PORT_NAME, CARRIER_CODE,    CARRIER_NAME,   " +
                                                " AGENT_CODE,    AGENT_NAME,          ITEM_CODE,          ITEM_NAME,       BOOKING_NO,     " +
                                                " FR_M_TERM,     FR_TERM,       PKG_QTY,             PKG_UNIT,           G_WT,            DIMENSION,      " +
                                                " CNTR_QTY,      CARGO_C_TM,          DOCU_C_TM,          UP_CODE,         UP_PLACE,       " +
                                                " DOWN_CODE,     DOWN_PLACE,          PICKUP_PLACE,       PICKUP_PIC,      PICKUP_TEL,     " +
                                                " PICKUP_TM,     PICKUP_ID,           BRING_ID,           BRING_PLACE,     BRING_PIC,      " +
                                                " BRING_TEL,     PORT_1_ETD,          PORT_1_ETA,         DLI_ETA,         FM_SALES_ID,     FM_SALES_NAME,  " +
                                                " FM_CS_ID,      FM_CS_NAME,          FM_OP_ID,           FM_OP_NAME,      REMARK_1,       " +
                                                " REMARK_2,      REMARK_3,            REMARK_4,           REMARK_5,        BOOKING_DT,     " +
                                                " CLOSE_FLAG,    W_ID,                W_DT,               S_ID,            PO_NO,          " +
                                                " VESSEL,        VOYAGE,              FCL_LCL,            CARGO_TYPE,      PROFIT,         " +
                                                " DIRECT_BL,     TRUCK_ID,            TRUCK_NAME,         TRUCK_PIC_ID,    TRUCK_PIC_NAME, " +
                                                " CLEARANCE_ID,  CLEARANCE_NAME,      INSURANCE_ID,       INSURANCE_NAME,  COLOAD_CODE,    " +
                                                " COLOAD_NAME,   SALES_NO,            DG_CARGO,           CNEE_CODE,       CNEE_NAME,      " +
                                                " INV_NO,        WORK_LIST,           CUST_H_ID,          CUST_H_NAME                      " +

                        " ) VALUES ( " +

                        "'" + sArg_Booking_No + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                        "'" + sArg_MBL_No + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + " , " +

                        "'" + sShip_Method + "'" + " , " +
                        "'" + sShip_Type + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Dli_Port_Code.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Dli_Port_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +
                        "'" + sBooking_No + "'" + " , " +

                        "'" + _frm.cbo_M_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +

                        "'" + sCNTR_QTY + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sCargo_C_Time + "'" + " , " +
                //"'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                //"'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                        //===== 2016-08-05 반입지 추가
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPort_1_ETD + "'" + " , " +
                //"'" + sPort_1_ETA + "'" + " , " +
                //"'" + sDli_ETA + "'" + " , " +

                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.mom_Remark2.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_PO_No.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + sVessel + "'" + " , " +
                        "'" + sVoyage + "'" + " , " +

                        "'" + sFCL_LCL + "'" + " , " +
                        "'" + sCargoType + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL + "'" + " , " +

                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo + "'" + " , " +
                        "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Work_List.Text + "'" + " , " +
                        "'" + _frm.pop_Customs_Office.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Customs_Office.Text.Trim() + "'" + "   " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string copy_Booking_AO(Form.frmBookingInput_AO frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method = "", sShip_Type = "", sTemp = "", sCargo_C_Time = "", sDOCU_C_Time = "", sPICKUP_Time = "";
            string sDirect_BL = "", sItem_Name = "", sDG_Cargo = "", sOriginal_Doc_Pickup = "";

            //=====
            Form.frmBookingInput_AO _frm = frmA as frmBookingInput_AO;

            sShip_Method = "A";
            sShip_Type = "O";

            //=====
            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            if (sTemp != "")
                sCargo_C_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sCargo_C_Time = "";

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            if (sTemp != "")
                sDOCU_C_Time = (sTemp.Replace("_", "").Replace("-", "") + docTime.Trim().Replace("_", "").Replace(":", ""));
            else
                sDOCU_C_Time = "";

            //=====
            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            if (sTemp != "")
                sPICKUP_Time = (sTemp.Replace("_", "").Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace("_", "").Replace(":", ""));
            else
                sPICKUP_Time = "";

            //===== 운송모드에 따른 초기화 설정 
            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            //=====
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            if (_frm.chk_DG_Cargo.Checked == true)
            {
                sDG_Cargo = "Y";
            }
            else
            {
                sDG_Cargo = "";
            }

            if (_frm.chk_Origin_Doc_Pickup.Checked == true)
            {
                sOriginal_Doc_Pickup = "Y";
            }
            else
            {
                sOriginal_Doc_Pickup = "N";
            }

            //=====
            sqlText = "INSERT INTO F_OM_BOOKING ( B_REF_NO,          CUST_ID,          CUST_NAME,            MBL_NO,            HBL_NO,          " +
                                                " SHIP_METHOD,       SHIP_TYPE,        CUST_PIC_ID,          CUST_PIC_NAME,     CUST_TEL,        " +
                                                " CUST_FAX,          CUST_EMAIL,       DIRECT_BL,            POL_CODE,          POL_NAME,        " +
                                                " POD_CODE,          POD_NAME,         CARRIER_CODE,         CARRIER_NAME,      COLOAD_CODE,     CONSOL_CHECK,  " +
                                                " COLOAD_NAME,       AGENT_CODE,       AGENT_NAME,           ITEM_CODE,         ITEM_NAME,       " +
                                                " FR_TERM,           PKG_QTY,          PKG_UNIT,             G_WT,              C_WT,            " +
                                                " DIMENSION,         CARGO_C_TM,       DOCU_C_TM,            UP_CODE,           UP_PLACE,        " +
                                                " DOWN_CODE,         DOWN_PLACE,       PICKUP_ID,            PICKUP_PLACE,      PICKUP_PIC,      " +
                                                " PICKUP_TEL,        PICKUP_MOBILE,    PICKUP_TM,        BRING_ID,             BRING_PLACE,       BRING_PIC,       " +
                                                " BRING_TEL,         TRUCK_ID,         TRUCK_NAME,           TRUCK_PIC_ID,      TRUCK_PIC_NAME,  " +
                                                " PACKING_ID,        PACKING_NAME,     ORIGINAL_DOC_PICKUP,  CLEARANCE_ID,      CLEARANCE_NAME,    INSURANCE_ID,    " +
                                                " INSURANCE_NAME,    PORT_1_D_CODE,    PORT_1_D_NAME,        PORT_1_A_CODE,     PORT_1_A_NAME,   " +
                                                " PORT_1_ETD,        PORT_1_ETA,       PORT_2_D_CODE,        PORT_2_D_NAME,     PORT_2_A_CODE,   " +
                                                " PORT_2_A_NAME,     PORT_2_ETD,       PORT_2_ETA,           PORT_3_D_CODE,     PORT_3_D_NAME,   " +
                                                " PORT_3_A_CODE,     PORT_3_A_NAME,    PORT_3_ETD,           PORT_3_ETA,        FINAL_PORT_CODE, " +
                                                " FINAL_PORT_NAME,   FM_SALES_ID,      FM_SALES_NAME,        FM_CS_ID,          FM_CS_NAME,      " +
                                                " FM_OP_ID,          FM_OP_NAME,       REMARK_1,             REMARK_2,          REMARK_3,        " +
                                                " REMARK_4,          REMARK_5,         BOOKING_DT,           CLOSE_FLAG,        W_ID,            " +
                                                " W_DT,              S_ID,             FLT_NO_1,             FLT_NO_2,          FLT_NO_3,        " +
                                                " PORT_1_ETD_TIME,   PORT_1_ETA_TIME,  PORT_2_ETD_TIME,      PORT_2_ETA_TIME,   PORT_3_ETD_TIME, " +
                                                " PORT_3_ETA_TIME,   PROFIT,           SALES_NO,             DG_CARGO,          CNEE_CODE,       " +
                                                " CNEE_NAME " +
                        " ) VALUES ( " +

                        "'" + sArg_Booking_No.Trim() + "'" + " , " +
                        "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                        "'" + sArg_HBL_No.Trim() + "'" + " , " +

                        "'" + sShip_Method.Trim() + "'" + " , " +
                        "'" + sShip_Type.Trim() + "'" + " , " +
                        "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +
                        "'" + sDirect_BL.Trim() + "'" + " , " +
                        "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POL_Name.Text.Trim().Replace("'", "`") + "'" + " , " +

                        "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_POD_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                        "'" + _frm.cbo_Consol_Check.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_CoLoad_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Agent_POD_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                        "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                        "'" + sItem_Name + "'" + " , " +

                        "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +

                        "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sCargo_C_Time + "'" + " , " +
                //"'" + sDOCU_C_Time + "'" + " , " +
                        "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Place_Mobile.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + sPICKUP_Time + "'" + " , " +
                        "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                //"'" + _frm.pop_Packing.Text.Trim() + "'" + " , " +
                //"'" + _frm.txt_Packing.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                        "'" + _frm.cbo_Packing.Text.Trim() + "'" + " , " +

                        "'" + sOriginal_Doc_Pickup.Trim() + "'" + " , " +

                        "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + _frm.dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                //"'" + _frm.dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + _frm.dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                //"'" + _frm.dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + _frm.dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                //"'" + _frm.dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                        "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                        "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +
                        "'" + _frm.mom_Remark.Text.Trim() + "'" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "''" + " , " +
                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Close_Flag.Trim() + "'" + " , " +
                        "'" + Common.comVarUserID + "'" + " , " +

                        "'" + Common.comVarUserDate + "'" + " , " +
                        "'" + sArg_Source_ID + "'" + " , " +
                        "'" + _frm.txt_Port_1_FLTNo.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_2_FLTNo.Text.Trim() + "'" + " , " +
                        "'" + _frm.txt_Port_3_FLTNo.Text.Trim() + "'" + " , " +

                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                        "'" + "" + "'" + " , " +
                //"'" + _frm.txt_Port_1_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                //"'" + _frm.txt_Port_1_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                //"'" + _frm.txt_Port_2_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                //"'" + _frm.txt_Port_2_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                //"'" + _frm.txt_Port_3_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +

                        //"'" + _frm.txt_Port_3_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                        "'" + _frm.txt_Profit.Text.Trim().Replace(",", "") + "'" + " , " +
                        "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                        "'" + sDG_Cargo.Trim() + "'" + " , " +
                        "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +

                        "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + "  " +

                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string save_HBL_No(string sArg_B_Ref_No, string sArg_Seq, string sArg_HBL_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_HOUSE_DETAIL ( B_REF_NO, SEQ, HBL_NO ) VALUES ( " +
                        "'" + sArg_B_Ref_No + "'" + " , " +
                        "'" + sArg_Seq + "'" + " , " +
                        "'" + sArg_HBL_No + "'" + "  " +
                        " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string update_Booking(Form.frmBookingInput frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3;
            string sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo;
            string sBack_Office = "";

            //=====
            Form.frmBookingInput _frm = frmA as frmBookingInput;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            sCargo_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");

            //=====
            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            sDOCU_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + docTime.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            sPICKUP_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                if (_frm.rad_FCL.Checked == true)
                    sFCL_LCL = "F";
                else
                    sFCL_LCL = "L";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 40)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 40).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }

            //===== 
            sPO_No = _frm.txt_PO_No.Text.Trim();

            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //===== Back Office Check
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CUST_ID       = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                            " CUST_NAME     = " + "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                            " MBL_NO        = " + "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                            " HBL_NO        = " + "'" + sArg_HBL_No + "'" + " , " +
                            " SHIP_METHOD   = " + "'" + sShip_Method + "'" + " , " +
                            " SHIP_TYPE     = " + "'" + sShip_Type + "'" + " , " +
                            " CUST_PIC_ID   = " + "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                            " CUST_PIC_NAME = " + "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                            " CUST_TEL      = " + "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                            " CUST_FAX     = " + "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                            " CUST_EMAIL   = " + "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +

                            " POL_CODE     = " + "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                            " POL_NAME     = " + "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +

                            " POD_CODE     = " + "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                            " POD_NAME     = " + "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                            " CARRIER_CODE = " + "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                            " CARRIER_NAME = " + "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " COLOAD_CODE  = " + "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                            " COLOAD_NAME  = " + "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +

                            " AGENT_POL_CODE = " + "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_POL_NAME = " + "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                            " AGENT_CODE   = " + "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_NAME   = " + "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                            " ITEM_CODE    = " + "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                            " ITEM_NAME    = " + "'" + sItem_Name + "'" + " , " +
                            " BOOKING_NO   = " + "'" + sBooking_No + "'" + " , " +
                            " FR_TERM      = " + "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                            " PKG_QTY      = " + "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                            " PKG_UNIT     = " + "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                            " G_WT         = " + "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " C_WT         = " + "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " DIMENSION    = " + "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                            " CNTR_QTY     = " + "'" + sCNTR_QTY + "'" + " , " +
                            " CNTR_SEAL_NO = " + "'" + sCNTR_Seal_No + "'" + " , " +
                            " CARGO_C_TM   = " + "'" + sCargo_C_Time + "'" + " , " +

                            " DOCU_C_TM    = " + "'" + sDOCU_C_Time + "'" + " , " +
                            " UP_CODE      = " + "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                            " UP_PLACE     = " + "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                            " DOWN_CODE    = " + "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                            " DOWN_PLACE   = " + "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                            " PICKUP_PLACE = " + "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                            " PICKUP_PIC   = " + "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                            " PICKUP_TEL   = " + "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                            " PICKUP_TM    = " + "'" + sPICKUP_Time + "'" + " , " +
                            " PICKUP_ID    = " + "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                            //===== 2016-08-05 반입지 추가
                            " BRING_ID    = " + "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                            " BRING_PLACE    = " + "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                            " BRING_PIC    = " + "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                            " BRING_TEL    = " + "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +
                            " BRING_MOBILE    = " + "'" + _frm.txt_Bring_Mobile.Text.Trim() + "'" + " , " +

                            " PORT_1_D_CODE = " + "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                            " PORT_1_D_NAME = " + "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_1_A_CODE = " + "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                            " PORT_1_A_NAME = " + "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_1_ETD    = " + "'" + sPort_1_ETD + "'" + " , " +
                            " PORT_1_ETA    = " + "'" + sPort_1_ETA + "'" + " , " +
                            " PORT_2_D_CODE = " + "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                            " PORT_2_D_NAME = " + "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_2_A_CODE = " + "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                            " PORT_2_A_NAME = " + "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_2_ETD    = " + "'" + sPort_2_ETD + "'" + " , " +
                            " PORT_2_ETA    = " + "'" + sPort_2_ETA + "'" + " , " +
                            " PORT_3_D_CODE = " + "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                            " PORT_3_D_NAME = " + "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_3_A_CODE = " + "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                            " PORT_3_A_NAME = " + "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_3_ETD    = " + "'" + sPort_3_ETD + "'" + " , " +
                            " PORT_3_ETA    = " + "'" + sPort_3_ETA + "'" + " , " +

                            // 2016 - 07 - 05 김도연 Final Destination 추가
                            " FINAL_PORT_CODE = " + "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                            " FINAL_PORT_NAME = " + "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                            " FM_SALES_ID   = " + "'" + sSalesMan + "'" + " , " +

                            " FM_SALES_NAME = " + "'" + sSalesMan_Name + "'" + " , " +
                            " FM_CS_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_CS_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                            " FM_OP_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_OP_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            " REMARK_1      = " + "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " REMARK_2      = " + "''" + " , " +
                            " REMARK_3      = " + "''" + " , " +
                            " REMARK_4      = " + "''" + " , " +
                            " REMARK_5      = " + "''" + " , " +

                            //" BOOKING_DT    = " + "'" + sArg_Booking_No.Substring(3, 8) + "'" + " , " +
                            " CLOSE_FLAG    = " + "'" + "N" + "'" + " , " +
                            " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT          = " + "'" + Common.comVarUserDate + "'" + " , " +
                //" S_ID          = " + "'" + sArg_Source_ID + "'" + " , " +
                            " PO_NO         = " + "'" + sPO_No + "'" + " , " +
                            " VESSEL        = " + "'" + sVessel + "'" + " , " +
                            " VOYAGE        = " + "'" + sVoyage + "'" + " , " +
                            " FLT_NO_1      = " + "'" + sFLT_1 + "'" + " , " +
                            " FLT_NO_2      = " + "'" + sFLT_2 + "'" + " , " +

                            " FLT_NO_3        = " + "'" + sFLT_3 + "'" + " , " +
                            " PORT_1_ETD_TIME = " + "'" + sPort_1_ETD_Time + "'" + " , " +
                            " PORT_1_ETA_TIME = " + "'" + sPort_1_ETA_Time + "'" + " , " +
                            " PORT_2_ETD_TIME = " + "'" + sPort_2_ETD_Time + "'" + " , " +
                            " PORT_2_ETA_TIME = " + "'" + sPort_2_ETA_Time + "'" + " , " +
                            " PORT_3_ETD_TIME = " + "'" + sPort_3_ETD_Time + "'" + " , " +
                            " PORT_3_ETA_TIME = " + "'" + sPort_3_ETA_Time + "'" + " , " +

                            " FCL_LCL         = " + "'" + sFCL_LCL + "'" + " , " +
                            " CARGO_TYPE      = " + "'" + sCargoType + "'" + " , " +
                            " PROFIT          = " + "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                            " DIRECT_BL       = " + "'" + sDirect_BL + "'" + " , " +
                            " TRUCK_ID        = " + "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                            " TRUCK_NAME      = " + "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_ID    = " + "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_NAME  = " + "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_MAIL  = " + "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +
                            " CLEARANCE_ID    = " + "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                            " CLEARANCE_NAME  = " + "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                            " INSURANCE_ID    = " + "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                            " INSURANCE_NAME  = " + "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                            " NEW_NOMI        = " + "'" + sNew_NOMI + "'" + " , " +
                            " SALES_NO        = " + "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                            " DG_CARGO        = " + "'" + sDG_Cargo + "'" + ", " +

                            " HBL_NO_TARGET        = " + "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + " , " +
                            " BACK_OFFICE     = " + "'" + sBack_Office + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string update_Booking_SI(Form.frmBookingInput_SI frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sPort_2_ETD, sPort_2_ETA, sPort_3_ETD, sPort_3_ETA;
            string sFLT_1, sFLT_2, sFLT_3;
            string sPort_1_ETD_Time, sPort_1_ETA_Time, sPort_2_ETD_Time, sPort_2_ETA_Time, sPort_3_ETD_Time, sPort_3_ETA_Time;
            string sVessel, sVoyage, sFCL_LCL = "", sCargoType, sCNTR_QTY, sCNTR_Seal_No, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sNew_NOMI, sDG_Cargo;
            string sBack_Office = "";
            string sDli_ETA = "", sSwitch_BL = "";

            //=====
            Form.frmBookingInput_SI _frm = frmA as frmBookingInput_SI;

            sShip_Method = Common.get_shipMethod_to_Code(_frm.cbo_Ship_Method.Text.Trim());
            sShip_Type = Common.get_shipType_to_Code(_frm.cbo_Ship_Type.Text.Trim());

            //=====
            sTemp = _frm.dtm_Dli_ETA.Text.Trim();
            sDli_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //=====
            if (_frm.chk_Switch_BL.Checked == true)
                sSwitch_BL = "Y";
            else
                sSwitch_BL = "";

            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            sCargo_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");

            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";

            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            sDOCU_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + docTime.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            sPICKUP_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETD.Text.Trim();
            sPort_2_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_2_ETA.Text.Trim();
            sPort_2_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETD.Text.Trim();
            sPort_3_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_3_ETA.Text.Trim();
            sPort_3_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            if (sShip_Method == "S")
            {
                //=====
                sVessel = _frm.txt_Vessel.Text.Trim();
                sVoyage = _frm.txt_Voyage.Text.Trim();

                //=====
                if (_frm.cbo_Fcl_Lcl.Text.Trim() == "FCL")
                    sFCL_LCL = "F";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "LCL")
                    sFCL_LCL = "L";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "CONSOL")
                    sFCL_LCL = "C";
                else if (_frm.cbo_Fcl_Lcl.Text.Trim() == "BULK")
                    sFCL_LCL = "B";

                sCargoType = _frm.cbo_CargoType.Text;

                sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
                if (sCNTR_QTY != "")
                {
                    if (sCNTR_QTY.Length > 40)
                        sCNTR_QTY = sCNTR_QTY.Substring(1, 40).Trim();
                }

                sCNTR_Seal_No = _frm.txt_CNTR_Seal_No.Text.Trim();
                sBooking_No = _frm.txt_Booking_No.Text.Trim();

                if (_frm.chk_Direct_BL.Checked == true)
                    sDirect_BL = "Y";
                else
                    sDirect_BL = "";

                sFLT_1 = ""; sFLT_2 = ""; sFLT_3 = "";
                sPort_1_ETD_Time = ""; sPort_1_ETA_Time = ""; sPort_2_ETD_Time = ""; sPort_2_ETA_Time = "";
                sPort_3_ETD_Time = ""; sPort_3_ETA_Time = "";
            }
            else
            {
                //=====
                sFLT_1 = _frm.txt_Port_1_FLTNo.Text.Trim();
                sFLT_2 = _frm.txt_Port_2_FLTNo.Text.Trim();
                sFLT_3 = _frm.txt_Port_3_FLTNo.Text.Trim();
                sPort_1_ETD_Time = _frm.txt_Port_1_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_1_ETA_Time = _frm.txt_Port_1_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_2_ETD_Time = _frm.txt_Port_2_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_2_ETA_Time = _frm.txt_Port_2_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sPort_3_ETD_Time = _frm.txt_Port_3_ETD_Time.Text.Trim().Replace(":", "").Replace("_", "");
                sPort_3_ETA_Time = _frm.txt_Port_3_ETA_Time.Text.Trim().Replace(":", "").Replace("_", "");

                sVessel = ""; sVoyage = ""; sFCL_LCL = ""; sCargoType = ""; sCNTR_QTY = ""; sCNTR_Seal_No = ""; sBooking_No = ""; sDirect_BL = "";
            }

            //===== 
            sPO_No = _frm.txt_PO_No.Text.Trim();

            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            //===== NEW NOMI
            if (_frm.chk_New_Nomi.Checked == true) sNew_NOMI = "Y";
            else sNew_NOMI = "N";

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            //===== Back Office Check
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            string multihbl = "0";
            if (_frm.chk_hbl.Checked)
            {
                multihbl = "1";
            }

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CUST_ID       = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                            " CUST_NAME     = " + "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                            " MBL_NO        = " + "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                            " HBL_NO        = " + "'" + sArg_HBL_No + "'" + " , " +
                            " SHIP_METHOD   = " + "'" + sShip_Method + "'" + " , " +
                            " SHIP_TYPE     = " + "'" + sShip_Type + "'" + " , " +
                            " CUST_PIC_ID   = " + "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                            " CUST_PIC_NAME = " + "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                            " CUST_TEL      = " + "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                            " CUST_FAX     = " + "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                            " CUST_EMAIL   = " + "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +

                            " POL_CODE     = " + "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                            " POL_NAME     = " + "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +

                            " POD_CODE     = " + "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                            " POD_NAME     = " + "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +
                            " CARRIER_CODE = " + "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                            " CARRIER_NAME = " + "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " COLOAD_CODE  = " + "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                            " COLOAD_NAME  = " + "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +

                            " AGENT_POL_CODE = " + "'" + _frm.pop_POL_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_POL_NAME = " + "'" + _frm.txt_Agent_POL_Name.Text.Trim() + "'" + " , " +

                            " AGENT_CODE   = " + "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_NAME   = " + "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                            " ITEM_CODE    = " + "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                            " ITEM_NAME    = " + "'" + sItem_Name + "'" + " , " +
                            " BOOKING_NO   = " + "'" + sBooking_No + "'" + " , " +
                            " FR_TERM      = " + "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                            " PKG_QTY      = " + "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                            " PKG_UNIT     = " + "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                            " G_WT         = " + "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " C_WT         = " + "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " DIMENSION    = " + "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                            " CNTR_QTY     = " + "'" + sCNTR_QTY + "'" + " , " +
                            " CNTR_SEAL_NO = " + "'" + sCNTR_Seal_No + "'" + " , " +
                            " CARGO_C_TM   = " + "'" + sCargo_C_Time + "'" + " , " +

                            " DOCU_C_TM    = " + "'" + sDOCU_C_Time + "'" + " , " +
                            " UP_CODE      = " + "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                            " UP_PLACE     = " + "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                            " DOWN_CODE    = " + "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                            " DOWN_PLACE   = " + "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                            " PICKUP_PLACE = " + "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                            " PICKUP_PIC   = " + "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                            " PICKUP_TEL   = " + "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                            " PICKUP_TM    = " + "'" + sPICKUP_Time + "'" + " , " +
                            " PICKUP_ID    = " + "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                            //===== 2016-08-05 반입지 추가
                            " BRING_ID    = " + "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                            " BRING_PLACE    = " + "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                            " BRING_PIC    = " + "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                            " BRING_TEL    = " + "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                            " PORT_1_D_CODE = " + "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                            " PORT_1_D_NAME = " + "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_1_A_CODE = " + "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                            " PORT_1_A_NAME = " + "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_1_ETD    = " + "'" + sPort_1_ETD + "'" + " , " +
                            " PORT_1_ETA    = " + "'" + sPort_1_ETA + "'" + " , " +
                            " PORT_2_D_CODE = " + "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                            " PORT_2_D_NAME = " + "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_2_A_CODE = " + "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +

                            " PORT_2_A_NAME = " + "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_2_ETD    = " + "'" + sPort_2_ETD + "'" + " , " +
                            " PORT_2_ETA    = " + "'" + sPort_2_ETA + "'" + " , " +
                            " PORT_3_D_CODE = " + "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                            " PORT_3_D_NAME = " + "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +
                            " PORT_3_A_CODE = " + "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                            " PORT_3_A_NAME = " + "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +
                            " PORT_3_ETD    = " + "'" + sPort_3_ETD + "'" + " , " +
                            " PORT_3_ETA    = " + "'" + sPort_3_ETA + "'" + " , " +

                            // 2016 - 07 - 05 김도연 Final Destination 추가
                            " FINAL_PORT_CODE = " + "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                            " FINAL_PORT_NAME = " + "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                            " FM_SALES_ID   = " + "'" + sSalesMan + "'" + " , " +

                            " FM_SALES_NAME = " + "'" + sSalesMan_Name + "'" + " , " +
                            " FM_CS_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_CS_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                            " FM_OP_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_OP_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            " REMARK_1      = " + "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " REMARK_2      = " + "''" + " , " +
                            " REMARK_3      = " + "''" + " , " +
                            " REMARK_4      = " + "''" + " , " +
                            " REMARK_5      = " + "''" + " , " +

                            //" BOOKING_DT    = " + "'" + sArg_Booking_No.Substring(3, 8) + "'" + " , " +
                            " CLOSE_FLAG    = " + "'" + "N" + "'" + " , " +
                            " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT          = " + "'" + Common.comVarUserDate + "'" + " , " +
                //" S_ID          = " + "'" + sArg_Source_ID + "'" + " , " +
                            " PO_NO         = " + "'" + sPO_No + "'" + " , " +
                            " VESSEL        = " + "'" + sVessel + "'" + " , " +
                            " VOYAGE        = " + "'" + sVoyage + "'" + " , " +
                            " FLT_NO_1      = " + "'" + sFLT_1 + "'" + " , " +
                            " FLT_NO_2      = " + "'" + sFLT_2 + "'" + " , " +

                            " FLT_NO_3        = " + "'" + sFLT_3 + "'" + " , " +
                            " PORT_1_ETD_TIME = " + "'" + sPort_1_ETD_Time + "'" + " , " +
                            " PORT_1_ETA_TIME = " + "'" + sPort_1_ETA_Time + "'" + " , " +
                            " PORT_2_ETD_TIME = " + "'" + sPort_2_ETD_Time + "'" + " , " +
                            " PORT_2_ETA_TIME = " + "'" + sPort_2_ETA_Time + "'" + " , " +
                            " PORT_3_ETD_TIME = " + "'" + sPort_3_ETD_Time + "'" + " , " +
                            " PORT_3_ETA_TIME = " + "'" + sPort_3_ETA_Time + "'" + " , " +

                            " FCL_LCL         = " + "'" + sFCL_LCL + "'" + " , " +
                            " CARGO_TYPE      = " + "'" + sCargoType + "'" + " , " +
                            " PROFIT          = " + "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                            " DIRECT_BL       = " + "'" + sDirect_BL + "'" + " , " +
                            " TRUCK_ID        = " + "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                            " TRUCK_NAME      = " + "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_ID    = " + "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_NAME  = " + "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_MAIL  = " + "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +
                            " CLEARANCE_ID    = " + "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                            " CLEARANCE_NAME  = " + "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                            " INSURANCE_ID    = " + "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                            " INSURANCE_NAME  = " + "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                            " NEW_NOMI        = " + "'" + sNew_NOMI + "'" + " , " +
                            " SALES_NO        = " + "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                            " DG_CARGO        = " + "'" + sDG_Cargo + "'" + ", " +

                            " BACK_OFFICE         = " + "'" + sBack_Office + "'" + ",   " +
                            " HBL_NO_TARGET       = " + "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + ",   " +
                            " DELIVERY_PORT_CODE  = " + "'" + _frm.pop_Dli_Port_Code.Text.Trim() + "'" + ",   " +
                            " DELIVERY_PORT_NAME  = " + "'" + _frm.txt_Dli_Port_Name.Text.Trim() + "'" + ",   " +
                            " DLI_ETA             = " + "'" + sDli_ETA + "'" + ",   " +
                            " SWITCH_BL           = " + "'" + sSwitch_BL + "'" + ",   " +
                            " INBOUND_SHPR_CODE = " + "'" + _frm.pop_Shipper_ID.Text.Trim() + "'" + " , " +
                            " INBOUND_SHPR_NAME = " + "'" + multihbl + "'" + "  " +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string update_Booking_SO(Form.frmBookingInput_SO frmA, string sArg_Booking_No, string sArg_MBL_No, string sArg_HBL_No, string sArg_Source_ID)
        {
            //=====
            string sqlText = null;

            //=====
            string sShip_Method, sShip_Type, sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sPort_1_ETD, sPort_1_ETA, sDli_ETA;
            string sVessel, sVoyage, sFCL_LCL, sCargoType, sCNTR_QTY, sBooking_No;
            string sSalesMan, sSalesMan_Name, sCS_ID, sCS_Name, sOP_ID, sOP_Name;
            string sPO_No, sDirect_BL, sItem_Name, sDG_Cargo;
            string sBack_Office = "";

            //=====
            Form.frmBookingInput_SO _frm = frmA as frmBookingInput_SO;

            sShip_Method = "S";
            sShip_Type = "O";

            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            sCargo_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");

            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";
            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            sDOCU_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + docTime.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            sPICKUP_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Port_1_ETD.Text.Trim();
            sPort_1_ETD = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Port_1_ETA.Text.Trim();
            sPort_1_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            sTemp = _frm.dtm_Dli_ETA.Text.Trim();
            sDli_ETA = (sTemp.Replace("_", "")).Replace("-", "");

            //===== 운송모드에 따른 초기화 설정 
            //=====
            sVessel = _frm.txt_Vessel.Text.Trim();
            sVoyage = _frm.txt_Voyage.Text.Trim();

            if (_frm.rad_FCL.Checked == true)
                sFCL_LCL = "F";
            else
                sFCL_LCL = "L";

            sCargoType = _frm.cbo_CargoType.Text;

            sCNTR_QTY = _frm.txt_CNTR_QTY.Text.Trim();
            if (sCNTR_QTY != "")
            {
                if (sCNTR_QTY.Length > 40)
                    sCNTR_QTY = sCNTR_QTY.Substring(1, 40).Trim();
            }

            sBooking_No = _frm.txt_Booking_No.Text.Trim();

            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            //===== 
            sPO_No = _frm.txt_PO_No.Text.Trim();

            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 50)
                    sItem_Name = sItem_Name.Substring(1, 50).Trim();
            }

            sSalesMan = _frm.pop_FM_Sales.Text.Trim();
            sSalesMan_Name = _frm.txt_FM_Sales_Name.Text.Trim();
            sCS_ID = _frm.pop_FM_CS.Text.Trim();
            sCS_Name = _frm.txt_FM_CS_Name.Text.Trim();
            sOP_ID = _frm.pop_FM_OP.Text.Trim();
            sOP_Name = _frm.txt_FM_OP_Name.Text.Trim();

            // D/G Cargo 2016 - 06 - 28 김도연
            if (_frm.cbo_CargoType.Text != "LCL")
            {
                if (_frm.chk_DG_Cargo.Checked == true)
                    sDG_Cargo = "Y";
                else
                    sDG_Cargo = "";
            }
            else
            {
                sDG_Cargo = "";
            }

            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            string multihbl = "0";
            if (_frm.chk_hbl.Checked)
            {
                multihbl = "1";
            }

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CUST_ID       = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                            " CUST_NAME     = " + "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                            " MBL_NO        = " + "'" + sArg_MBL_No + "'" + " , " +
                            " HBL_NO        = " + "'" + sArg_HBL_No + "'" + " , " +
                            " SHIP_METHOD   = " + "'" + sShip_Method + "'" + " , " +
                            " SHIP_TYPE     = " + "'" + sShip_Type + "'" + " , " +
                            " CUST_PIC_ID   = " + "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                            " CUST_PIC_NAME = " + "'" + _frm.txt_PIC_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " CUST_TEL      = " + "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +

                            " CUST_FAX     = " + "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                            " CUST_EMAIL   = " + "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +

                            " POL_CODE     = " + "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                            " POL_NAME     = " + "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +

                            " POD_CODE     = " + "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                            " POD_NAME     = " + "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +

                            " DELIVERY_PORT_CODE = " + "'" + _frm.pop_Dli_Port_Code.Text.Trim() + "'" + " , " +
                            " DELIVERY_PORT_NAME = " + "'" + _frm.txt_Dli_Port_Name.Text.Trim() + "'" + " , " +

                            " CARRIER_CODE = " + "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                            " CARRIER_NAME = " + "'" + _frm.txt_Carr_Name.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " COLOAD_CODE  = " + "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                            " COLOAD_NAME  = " + "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +

                            " AGENT_CODE   = " + "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_NAME   = " + "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                            " ITEM_CODE    = " + "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                            " ITEM_NAME    = " + "'" + sItem_Name + "'" + " , " +
                            " BOOKING_NO   = " + "'" + sBooking_No + "'" + " , " +
                            " FR_M_TERM      = " + "'" + _frm.cbo_M_Term.Text.Trim() + "'" + " , " +
                            " FR_TERM      = " + "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +
                            " PKG_QTY      = " + "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                            " PKG_UNIT     = " + "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                            " G_WT         = " + "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " DIMENSION    = " + "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +
                            " CNTR_QTY     = " + "'" + sCNTR_QTY + "'" + " , " +
                            " CARGO_C_TM   = " + "'" + sCargo_C_Time + "'" + " , " +

                            " DOCU_C_TM    = " + "'" + sDOCU_C_Time + "'" + " , " +
                            " UP_CODE      = " + "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                            " UP_PLACE     = " + "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +
                            " DOWN_CODE    = " + "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                            " DOWN_PLACE   = " + "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +
                            " PICKUP_PLACE = " + "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                            " PICKUP_PIC   = " + "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                            " PICKUP_TEL   = " + "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                            " PICKUP_TM    = " + "'" + sPICKUP_Time + "'" + " , " +
                            " PICKUP_ID    = " + "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +

                            //===== 2016-08-05 반입지 추가
                            " BRING_ID    = " + "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                            " BRING_PLACE    = " + "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                            " BRING_PIC    = " + "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                            " BRING_TEL    = " + "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                            " PORT_1_ETD    = " + "'" + sPort_1_ETD + "'" + " , " +
                            " PORT_1_ETA    = " + "'" + sPort_1_ETA + "'" + " , " +
                            " DLI_ETA    = " + "'" + sDli_ETA + "'" + " , " +

                            " FM_SALES_ID   = " + "'" + sSalesMan + "'" + " , " +

                            " FM_SALES_NAME = " + "'" + sSalesMan_Name + "'" + " , " +
                            " FM_CS_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_CS_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            // 현재 CS팀으로 통합되어 OP -> CS 같이 저장
                            " FM_OP_ID      = " + "'" + sCS_ID + "'" + " , " +
                            " FM_OP_NAME    = " + "'" + sCS_Name + "'" + " , " +

                            " REMARK_1      = " + "'" + _frm.mom_Remark.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " REMARK_2      = " + "'" + _frm.mom_Remark2.Text.Trim().Replace("'", "`") + "'" + " , " +
                            " REMARK_3      = " + "''" + " , " +
                            " REMARK_4      = " + "''" + " , " +
                            " REMARK_5      = " + "''" + " , " +

                            //" BOOKING_DT    = " + "'" + sArg_Booking_No.Substring(3, 8) + "'" + " , " +
                            " CLOSE_FLAG    = " + "'" + "N" + "'" + " , " +
                            " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT          = " + "'" + Common.comVarUserDate + "'" + " , " +
                //" S_ID          = " + "'" + sArg_Source_ID + "'" + " , " +
                            " PO_NO         = " + "'" + sPO_No + "'" + " , " +
                            " VESSEL        = " + "'" + sVessel + "'" + " , " +
                            " VOYAGE        = " + "'" + sVoyage + "'" + " , " +

                            " FCL_LCL         = " + "'" + sFCL_LCL + "'" + " , " +
                            " CARGO_TYPE      = " + "'" + sCargoType + "'" + " , " +
                            " PROFIT          = " + "'" + _frm.txt_Profit.Text.Trim() + "'" + " , " +
                            " DIRECT_BL       = " + "'" + sDirect_BL + "'" + " , " +
                            " TRUCK_ID        = " + "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                            " TRUCK_NAME      = " + "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_ID    = " + "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_NAME  = " + "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_MAIL  = " + "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_CELL_PHONE  = " + "'" + _frm.txt_Truck_PIC_Mobile.Text.Trim() + "'" + " , " +
                            " CLEARANCE_ID    = " + "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                            " CLEARANCE_NAME  = " + "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +
                            " INSURANCE_ID    = " + "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                            " INSURANCE_NAME  = " + "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +
                            " SALES_NO        = " + "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                            " DG_CARGO        = " + "'" + sDG_Cargo + "'" + " , " +

                            " CNEE_CODE       = " + "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +
                            " CNEE_NAME       = " + "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                            " INV_NO          = " + "'" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                            " WORK_LIST       = " + "'" + _frm.txt_Work_List.Text.Replace("'", "`") + "'" + " , " +
                            " CUST_H_ID       = " + "'" + _frm.pop_Customs_Office.Text.Trim() + "'" + " , " +
                            " CUST_H_NAME     = " + "'" + _frm.txt_Customs_Office.Text.Trim() + "'" + " ,  " +
                            " BACK_OFFICE     = " + "'" + sBack_Office + "'" + ",   " +
                            " HBL_NO_TARGET     = " + "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + "  , " +
                            " inbound_shpr_name     = " + "'" + multihbl + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }



        public static string update_Booking_AO(Form.frmBookingInput_AO frmA, string sArg_Booking_No, string sArg_HBL_No, string sArg_Source_ID)
        {
            //=====
            string sqlText = null;

            //=====
            string sTemp, sCargo_C_Time, sDOCU_C_Time, sPICKUP_Time;
            string sDirect_BL = "", sItem_Name = "", sDG_Cargo = "", sOriginal_Doc_Pickup = "";
            string sBack_Office = "";

            //=====
            Form.frmBookingInput_AO _frm = frmA as frmBookingInput_AO;

            sTemp = _frm.dtm_Cargo_C_TM.Text.Trim();
            sCargo_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");

            string docTime = "";
            docTime = _frm.txt_Doc_Close_Time.Text.Trim().Replace("_", "").Replace(":", "");
            if (docTime == "") docTime = "1200";
            sTemp = _frm.dtm_DOCU_C_TM.Text.Trim();
            sDOCU_C_Time = (sTemp.Replace("_", "")).Replace("-", "") + docTime.Trim().Replace(":", "").Replace("_", "");

            sTemp = _frm.dtm_Pickup_TM.Text.Trim();
            sPICKUP_Time = (sTemp.Replace("_", "")).Replace("-", "") + _frm.txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");

            if (_frm.chk_Direct_BL.Checked == true)
                sDirect_BL = "Y";
            else
                sDirect_BL = "";

            //===== 
            sItem_Name = _frm.txt_Item_Name.Text.Trim();
            if (sItem_Name != "")
            {
                if (sItem_Name.Length > 30)
                    sItem_Name = sItem_Name.Substring(1, 30).Trim();
            }

            //=====
            if (_frm.chk_DG_Cargo.Checked == true)
            {
                sDG_Cargo = "Y";
            }
            else
            {
                sDG_Cargo = "";
            }

            if (_frm.chk_Origin_Doc_Pickup.Checked == true)
            {
                sOriginal_Doc_Pickup = "Y";
            }
            else
            {
                sOriginal_Doc_Pickup = "N";
            }

            //===== Back Office Data [2018.10.11 김철희]
            if (_frm.chk_Back_Office_Input.Checked == true)
            {
                sBack_Office = "Y";
            }

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +

                            " CUST_ID = " + "'" + _frm.pop_Cust_ID.Text.Trim() + "'" + " , " +
                            " CUST_NAME = " + "'" + _frm.txt_Cust_Name.Text.Trim() + "'" + " , " +
                            " MBL_NO = " + "'" + _frm.cbo_MBL_No.Text.Trim() + "'" + " , " +
                            " HBL_NO = " + "'" + sArg_HBL_No.Trim() + "'" + " , " +

                            " CUST_PIC_ID = " + "'" + _frm.pop_PIC_ID.Text.Trim() + "'" + " , " +
                            " CUST_PIC_NAME = " + "'" + _frm.txt_PIC_Name.Text.Trim() + "'" + " , " +
                            " CUST_TEL = " + "'" + _frm.txt_Cust_TEL.Text.Trim() + "'" + " , " +
                            " CUST_FAX = " + "'" + _frm.txt_Cust_FAX.Text.Trim() + "'" + " , " +
                            " CUST_EMAIL = " + "'" + _frm.txt_Cust_EMail.Text.Trim() + "'" + " , " +

                            " DIRECT_BL = " + "'" + sDirect_BL.Trim() + "'" + " , " +

                            " POL_CODE = " + "'" + _frm.pop_POL.Text.Trim() + "'" + " , " +
                            " POL_NAME = " + "'" + _frm.txt_POL_Name.Text.Trim() + "'" + " , " +

                            " POD_CODE = " + "'" + _frm.pop_POD.Text.Trim() + "'" + " , " +
                            " POD_NAME = " + "'" + _frm.txt_POD_Name.Text.Trim() + "'" + " , " +

                            " CARRIER_CODE = " + "'" + _frm.pop_Carr.Text.Trim() + "'" + " , " +
                            " CARRIER_NAME = " + "'" + _frm.txt_Carr_Name.Text.Trim() + "'" + " , " +

                            " COLOAD_CODE = " + "'" + _frm.pop_CoLoad.Text.Trim() + "'" + " , " +
                            " COLOAD_NAME = " + "'" + _frm.txt_CoLoad_Name.Text.Trim() + "'" + " , " +

                            " CONSOL_CHECK = " + "'" + _frm.cbo_Consol_Check.Text.Trim() + "'" + " , " +

                            " AGENT_CODE = " + "'" + _frm.pop_POD_Agent.Text.Trim() + "'" + " , " +
                            " AGENT_NAME = " + "'" + _frm.txt_Agent_POD_Name.Text.Trim() + "'" + " , " +

                            " ITEM_CODE = " + "'" + _frm.pop_Item.Text.Trim() + "'" + " , " +
                            " ITEM_NAME = " + "'" + sItem_Name + "'" + " , " +

                            " FR_TERM = " + "'" + _frm.cbo_Term.Text.Trim() + "'" + " , " +

                            " PKG_QTY = " + "'" + _frm.txt_PKG_QTY.Text.Trim().Replace(",", "") + "'" + " , " +
                            " PKG_UNIT = " + "'" + _frm.cbo_UNIT.Text.Trim() + "'" + " , " +
                            " G_WT = " + "'" + _frm.txt_G_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " C_WT = " + "'" + _frm.txt_C_WT.Text.Trim().Replace(",", "") + "'" + " , " +
                            " DIMENSION = " + "'" + _frm.txt_Dimension.Text.Trim().Replace(",", "") + "'" + " , " +

                            " CARGO_C_TM = " + "'" + sCargo_C_Time.Trim() + "'" + " , " +
                            " DOCU_C_TM = " + "'" + sDOCU_C_Time.Trim() + "'" + " , " +

                            " UP_CODE = " + "'" + _frm.pop_UP.Text.Trim() + "'" + " , " +
                            " UP_PLACE = " + "'" + _frm.txt_Up_Name.Text.Trim() + "'" + " , " +

                            " DOWN_CODE = " + "'" + _frm.pop_Down.Text.Trim() + "'" + " , " +
                            " DOWN_PLACE = " + "'" + _frm.txt_Down_Name.Text.Trim() + "'" + " , " +

                            " PICKUP_ID = " + "'" + _frm.txt_Place_Seq.Text.Trim() + "'" + " , " +
                            " PICKUP_PLACE = " + "'" + _frm.txt_Place_Addr.Text.Trim() + "'" + " , " +
                            " PICKUP_PIC = " + "'" + _frm.txt_Place_PIC.Text.Trim() + "'" + " , " +
                            " PICKUP_TEL = " + "'" + _frm.txt_Place_TEL.Text.Trim() + "'" + " , " +
                            " PICKUP_MOBILE = " + "'" + _frm.txt_Place_Mobile.Text.Trim() + "'" + " , " +
                            " PICKUP_TM = " + "'" + sPICKUP_Time.Trim() + "'" + " , " +

                            " BRING_ID = " + "'" + _frm.txt_Bring_Seq.Text.Trim() + "'" + " , " +
                            " BRING_PLACE = " + "'" + _frm.txt_Bring_Addr.Text.Trim() + "'" + " , " +
                            " BRING_PIC = " + "'" + _frm.txt_Bring_PIC.Text.Trim() + "'" + " , " +
                            " BRING_TEL = " + "'" + _frm.txt_Bring_TEL.Text.Trim() + "'" + " , " +

                            " TRUCK_ID = " + "'" + _frm.pop_Truck.Text.Trim() + "'" + " , " +
                            " TRUCK_NAME = " + "'" + _frm.txt_Truck_Name.Text.Trim() + "'" + " , " +

                            " TRUCK_PIC_ID = " + "'" + _frm.pop_Truck_PIC_ID.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_NAME = " + "'" + _frm.txt_Truck_PIC_Name.Text.Trim() + "'" + " , " +
                            " TRUCK_PIC_MAIL  = " + "'" + _frm.txt_Truck_PIC_Email.Text.Trim() + "'" + " , " +

                            //" PACKING_ID = " + "'" + _frm.pop_Packing.Text.Trim() + "'" + " , " +
                //" PACKING_NAME = " + "'" + _frm.txt_Packing.Text.Trim() + "'" + " , " +

                            " PACKING_NAME = " + "'" + _frm.cbo_Packing.Text.Trim() + "'" + " , " +

                            " ORIGINAL_DOC_PICKUP = " + "'" + sOriginal_Doc_Pickup.Trim() + "'" + " , " +

                            " CLEARANCE_ID = " + "'" + _frm.pop_Clearance.Text.Trim() + "'" + " , " +
                            " CLEARANCE_NAME = " + "'" + _frm.txt_Clearance_Name.Text.Trim() + "'" + " , " +

                            " INSURANCE_ID = " + "'" + _frm.pop_Insurance.Text.Trim() + "'" + " , " +
                            " INSURANCE_NAME = " + "'" + _frm.txt_Insurance_Name.Text.Trim() + "'" + " , " +

                            " PORT_1_D_CODE = " + "'" + _frm.pop_Port_1_From.Text.Trim() + "'" + " , " +
                            " PORT_1_D_NAME = " + "'" + _frm.txt_Port_1_From_Name.Text.Trim() + "'" + " , " +

                            " PORT_1_A_CODE = " + "'" + _frm.pop_Port_1_To.Text.Trim() + "'" + " , " +
                            " PORT_1_A_NAME = " + "'" + _frm.txt_Port_1_To_Name.Text.Trim() + "'" + " , " +

                            " PORT_1_ETD = " + "'" + _frm.dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                            " PORT_1_ETA = " + "'" + _frm.dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +

                            " PORT_2_D_CODE = " + "'" + _frm.pop_Port_2_From.Text.Trim() + "'" + " , " +
                            " PORT_2_D_NAME = " + "'" + _frm.txt_Port_2_From_Name.Text.Trim() + "'" + " , " +

                            " PORT_2_A_CODE = " + "'" + _frm.pop_Port_2_To.Text.Trim() + "'" + " , " +
                            " PORT_2_A_NAME = " + "'" + _frm.txt_Port_2_To_Name.Text.Trim() + "'" + " , " +

                            " PORT_2_ETD = " + "'" + _frm.dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                            " PORT_2_ETA = " + "'" + _frm.dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +

                            " PORT_3_D_CODE = " + "'" + _frm.pop_Port_3_From.Text.Trim() + "'" + " , " +
                            " PORT_3_D_NAME = " + "'" + _frm.txt_Port_3_From_Name.Text.Trim() + "'" + " , " +

                            " PORT_3_A_CODE = " + "'" + _frm.pop_Port_3_To.Text.Trim() + "'" + " , " +
                            " PORT_3_A_NAME = " + "'" + _frm.txt_Port_3_To_Name.Text.Trim() + "'" + " , " +

                            " PORT_3_ETD = " + "'" + _frm.dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +
                            " PORT_3_ETA = " + "'" + _frm.dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "") + "'" + " , " +

                            " FINAL_PORT_CODE = " + "'" + _frm.pop_Final_D.Text.Trim() + "'" + " , " +
                            " FINAL_PORT_NAME = " + "'" + _frm.txt_Final_D_Name.Text.Trim() + "'" + " , " +

                            " FM_SALES_ID = " + "'" + _frm.pop_FM_Sales.Text.Trim() + "'" + " , " +
                            " FM_SALES_NAME = " + "'" + _frm.txt_FM_Sales_Name.Text.Trim() + "'" + " , " +

                            " FM_CS_ID = " + "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                            " FM_CS_NAME = " + "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                            " FM_OP_ID = " + "'" + _frm.pop_FM_CS.Text.Trim() + "'" + " , " +
                            " FM_OP_NAME = " + "'" + _frm.txt_FM_CS_Name.Text.Trim() + "'" + " , " +

                            " REMARK_1 = " + "'" + _frm.mom_Remark.Text.Trim() + "'" + " , " +
                            " REMARK_2 = " + "''" + " , " +
                            " REMARK_3 = " + "''" + " , " +
                            " REMARK_4 = " + "''" + " , " +
                            " REMARK_5 = " + "''" + " , " +

                            " CLOSE_FLAG    = " + "'" + "N" + "'" + " , " +
                            " W_ID          = " + "'" + Common.comVarUserID + "'" + " , " +
                            " W_DT          = " + "'" + Common.comVarUserDate + "'" + " , " +
                //" S_ID          = " + "'" + sArg_Source_ID + "'" + " , " +

                            " FLT_NO_1 = " + "'" + _frm.txt_Port_1_FLTNo.Text.Trim() + "'" + " , " +
                            " FLT_NO_2 = " + "'" + _frm.txt_Port_2_FLTNo.Text.Trim() + "'" + " , " +
                            " FLT_NO_3 = " + "'" + _frm.txt_Port_3_FLTNo.Text.Trim() + "'" + " , " +

                            " PORT_1_ETD_TIME = " + "'" + _frm.txt_Port_1_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                            " PORT_1_ETA_TIME = " + "'" + _frm.txt_Port_1_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +

                            " PORT_2_ETD_TIME = " + "'" + _frm.txt_Port_2_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                            " PORT_2_ETA_TIME = " + "'" + _frm.txt_Port_2_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +

                            " PORT_3_ETD_TIME = " + "'" + _frm.txt_Port_3_ETD_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +
                            " PORT_3_ETA_TIME = " + "'" + _frm.txt_Port_3_ETA_Time.Text.Trim().Replace("_", "").Replace(":", "") + "'" + " , " +

                            " PROFIT = " + "'" + _frm.txt_Profit.Text.Trim().Replace(",", "") + "'" + " , " +
                            " SALES_NO = " + "'" + _frm.txt_Sales_No.Text.Trim() + "'" + " , " +
                            " DG_CARGO = " + "'" + sDG_Cargo.Trim() + "'" + " , " +

                            " CNEE_CODE = " + "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +
                            " CNEE_NAME = " + "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + ",  " +

                            " HBL_NO_TARGET = " + "'" + _frm.txt_Target_Copy_Bl_No.Text.Trim() + "'" + ",  " +
                            " BACK_OFFICE     = " + "'" + sBack_Office + "'" + "   " +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string update_Booking_CIPL(string sArg_Booking_No, string sArg_CIPL_DIR, string sArg_CIPL_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CIPL_DATE = '" + Common.GetSystemDate_1() + "', " +
                            " CIPL_DIR = '" + sArg_CIPL_DIR + "', " +
                            " CIPL_F_NAME = '" + sArg_CIPL_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_CIPLOnly(string sArg_Booking_No, string sArg_CIPLOnly_DIR, string sArg_CIPLOnly_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CIPLONLY_DIR = '" + sArg_CIPLOnly_DIR + "', " +
                            " CIPLONLY_F_NAME = '" + sArg_CIPLOnly_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_CIPLPartner(string sArg_Booking_No, string sArg_CIPLPartner_DIR, string sArg_CIPLPartner_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CIPLPARTNER_DIR = '" + sArg_CIPLPartner_DIR + "', " +
                            " CIPLPARTNER_F_NAME = '" + sArg_CIPLPartner_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_MBLD(string sArg_Booking_No, string sArg_MBLD_DIR, string sArg_MBLD_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " MBLD_DIR = '" + sArg_MBLD_DIR + "', " +
                            " MBLD_F_NAME = '" + sArg_MBLD_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_MBLF(string sArg_Booking_No, string sArg_MBLF_DIR, string sArg_MBLF_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " MBLF_DIR = '" + sArg_MBLF_DIR + "', " +
                            " MBLF_F_NAME = '" + sArg_MBLF_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_Customs(string sArg_Booking_No, string sArg_Customs_DIR, string sArg_Customs_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CUSTOMS_DIR = '" + sArg_Customs_DIR + "', " +
                            " CUSTOMS_F_NAME = '" + sArg_Customs_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_Inbound_Doc(string sArg_Booking_No, string sArg_Inbound_Doc_DIR, string sArg_Inbound_Doc_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " INBOUND_DOC_DIR = '" + sArg_Inbound_Doc_DIR + "', " +
                            " INBOUND_DOC_F_NAME = '" + sArg_Inbound_Doc_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Booking_Inbound_Doc2(string sArg_Booking_No, string sArg_Inbound_Doc2_DIR, string sArg_Inbound_Doc2_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " INBOUND_DOC2_DIR = '" + sArg_Inbound_Doc2_DIR + "', " +
                            " INBOUND_DOC2_F_NAME = '" + sArg_Inbound_Doc2_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        //===== 추가 문서 
        public static string update_Booking_Customs2(string sArg_Booking_No, string sArg_Customs_DIR, string sArg_Customs_F_Name)
        {
            string sqlText = "";
            sqlText = "UPDATE F_OM_BOOKING SET " +
                            " CUSTOMS2_DIR = '" + sArg_Customs_DIR + "', " +
                            " CUSTOMS2_F_NAME = '" + sArg_Customs_F_Name + "'" +
                            " WHERE " +
                            " B_REF_NO        = " + "'" + sArg_Booking_No + "'";
            Common.DataReaderExcInsertUpdate(sqlText);
            return "UPDATE";
        }

        public static string update_Close(string sArg_Booking_No, string sArg_Close_Flag)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET CLOSE_FLAG = " + "'" + sArg_Close_Flag + "'" + " WHERE " +
                             "B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_CNTR_Seal_No(string sArg_Booking_No, string sArg_CNTR_Seal_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                             "CNTR_SEAL_NO = " + "'" + sArg_CNTR_Seal_No + "'" + " , " +
                             "W_ID         = " + "'" + Common.comVarUserID + "'" + " , " +
                             "W_DT         = " + "'" + Common.comVarUserDate + "'" + "   " +
                             "WHERE " +
                             "B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Booking(string sArg_Ref_No, string sArg_MBL_No, string sArg_HBL_No, string sArg_AGENT_CODE, string sArg_AGENT_NAME, string sArg_Vessel,
                                            string sArg_Voyage, string sArg_S_ETD, string sArg_S_ETA, string sArg_Booking_No,
                                            string sArg_Port_D_1, string sArg_Port_D_1_Name, string sArg_Port_A_1, string sArg_Port_A_1_Name,
                                            string sArg_FLT_1_No, string sArg_A_ETD_1, string sArg_A_ETD_Time_1, string sArg_A_ETA_1, string sArg_A_ETA_Time_1,
                                            string sArg_Port_D_2, string sArg_Port_D_2_Name, string sArg_Port_A_2, string sArg_Port_A_2_Name,
                                            string sArg_FLT_2_No, string sArg_A_ETD_2, string sArg_A_ETD_Time_2, string sArg_A_ETA_2, string sArg_A_ETA_Time_2,
                                            string sArg_Port_D_3, string sArg_Port_D_3_Name, string sArg_Port_A_3, string sArg_Port_A_3_Name,
                                            string sArg_FLT_3_No, string sArg_A_ETD_3, string sArg_A_ETD_Time_3, string sArg_A_ETA_3, string sArg_A_ETA_Time_3)
        {
            //=====
            string sqlText = null;

            //=====
            if (sArg_Voyage != "")
                sqlText = "UPDATE F_OM_BOOKING SET " +
                                 "MBL_NO          = " + "'" + sArg_MBL_No + "'" + " , " +
                                 "HBL_NO          = " + "'" + sArg_HBL_No + "'" + " , " +
                                 "AGENT_CODE      = " + "'" + sArg_AGENT_CODE + "'" + " , " +
                                 "AGENT_NAME      = " + "'" + sArg_AGENT_NAME + "'" + " , " +
                                 "VESSEL          = " + "'" + sArg_Vessel + "'" + " , " +
                                 "VOYAGE          = " + "'" + sArg_Voyage + "'" + " , " +
                                 "BOOKING_NO      = " + "'" + sArg_Booking_No + "'" + " , " +
                                 "PORT_1_ETD      = " + "'" + sArg_S_ETD.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_1_ETA      = " + "'" + sArg_S_ETA.Replace("-", "").Replace("_", "") + "'" + "   " +
                                 "WHERE " +
                                 "B_REF_NO        = " + "'" + sArg_Ref_No + "'";
            else
                sqlText = "UPDATE F_OM_BOOKING SET " +
                                 "MBL_NO          = " + "'" + sArg_MBL_No + "'" + " , " +
                                 "HBL_NO          = " + "'" + sArg_HBL_No + "'" + " , " +
                                 "AGENT_CODE      = " + "'" + sArg_AGENT_CODE + "'" + " , " +
                                 "AGENT_NAME      = " + "'" + sArg_AGENT_NAME + "'" + " , " +

                                 "PORT_1_D_CODE   = " + "'" + sArg_Port_D_1 + "'" + " , " +
                                 "PORT_1_D_NAME   = " + "'" + sArg_Port_D_1_Name + "'" + " , " +
                                 "PORT_1_A_CODE   = " + "'" + sArg_Port_A_1 + "'" + " , " +
                                 "PORT_1_A_NAME   = " + "'" + sArg_Port_A_1_Name + "'" + " , " +
                                 "FLT_NO_1        = " + "'" + sArg_FLT_1_No + "'" + " , " +
                                 "PORT_1_ETD      = " + "'" + sArg_A_ETD_1.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_1_ETD_TIME = " + "'" + sArg_A_ETD_Time_1.Replace(":", "") + "'" + " , " +
                                 "PORT_1_ETA      = " + "'" + sArg_A_ETA_1.Replace("-", "") + "'" + " , " +
                                 "PORT_1_ETA_TIME = " + "'" + sArg_A_ETA_Time_1.Replace(":", "") + "'" + " , " +

                                 "PORT_2_D_CODE   = " + "'" + sArg_Port_D_2 + "'" + " , " +
                                 "PORT_2_D_NAME   = " + "'" + sArg_Port_D_2_Name + "'" + " , " +
                                 "PORT_2_A_CODE   = " + "'" + sArg_Port_A_2 + "'" + " , " +
                                 "PORT_2_A_NAME   = " + "'" + sArg_Port_A_2_Name + "'" + " , " +
                                 "FLT_NO_2        = " + "'" + sArg_FLT_2_No + "'" + " , " +
                                 "PORT_2_ETD      = " + "'" + sArg_A_ETD_2.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_2_ETD_TIME = " + "'" + sArg_A_ETD_Time_2.Replace(":", "") + "'" + " , " +
                                 "PORT_2_ETA      = " + "'" + sArg_A_ETA_2.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_2_ETA_TIME = " + "'" + sArg_A_ETA_Time_2.Replace(":", "") + "'" + " , " +

                                 "PORT_3_D_CODE   = " + "'" + sArg_Port_D_3 + "'" + " , " +
                                 "PORT_3_D_NAME   = " + "'" + sArg_Port_D_3_Name + "'" + " , " +
                                 "PORT_3_A_CODE   = " + "'" + sArg_Port_A_3 + "'" + " , " +
                                 "PORT_3_A_NAME   = " + "'" + sArg_Port_A_3_Name + "'" + " , " +
                                 "FLT_NO_3        = " + "'" + sArg_FLT_3_No + "'" + " , " +
                                 "PORT_3_ETD      = " + "'" + sArg_A_ETD_3.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_3_ETD_TIME = " + "'" + sArg_A_ETD_Time_3.Replace(":", "") + "'" + " , " +
                                 "PORT_3_ETA      = " + "'" + sArg_A_ETA_3.Replace("-", "").Replace("_", "") + "'" + " , " +
                                 "PORT_3_ETA_TIME = " + "'" + sArg_A_ETA_Time_3.Replace(":", "") + "'" + "   " +

                                 "WHERE " +
                                 "B_REF_NO        = " + "'" + sArg_Ref_No + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Truck_Order_Date(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                             "TRUCK_PICKUP_MAIL_ORDER_TM = " + "'" + Common.GetSystemDate_1() + "'" + "   " +
                             "WHERE " +
                             "B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Truck_Order_EDI_Date(string sArg_Booking_No, string sArg_EDI_Date)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_BOOKING SET " +
                             "TRUCK_PICKUP_MAIL_ORDER_TM = " + "'" + sArg_EDI_Date + "'" + "   " +
                             "WHERE " +
                             "B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_CIPL_Customs_IMG(string sArg_Ref_No, string sArg_Gubun_CP_CU)
        {
            //=====
            string sqlText = null;

            //=====

            if (sArg_Gubun_CP_CU == "CP") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "CIPL_DIR          = " + "'" + "" + "'" + " , " +
                                                    "CIPL_F_NAME = " + "'" + "" + "'" + ",   " +
                                                    "CIPL_DATE = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "CU") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "CUSTOMS_DIR          = " + "'" + "" + "'" + " , " +
                                                    "CUSTOMS_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "CU2") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "CUSTOMS2_DIR          = " + "'" + "" + "'" + " , " +
                                                    "CUSTOMS2_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "INBOUND_DOC") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "INBOUND_DOC_DIR          = " + "'" + "" + "'" + " , " +
                                                    "INBOUND_DOC_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "INBOUND_DOC2") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "INBOUND_DOC2_DIR          = " + "'" + "" + "'" + " , " +
                                                    "INBOUND_DOC2_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "CIPLOnly") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "CIPLONLY_DIR          = " + "'" + "" + "'" + " , " +
                                                    "CIPLONLY_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "CIPLPartner") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "CIPLPARTNER_DIR          = " + "'" + "" + "'" + " , " +
                                                    "CIPLPARTNER_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "MBLD") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "MBLD_DIR          = " + "'" + "" + "'" + " , " +
                                                    "MBLD_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";

            if (sArg_Gubun_CP_CU == "MBLF") sqlText = "UPDATE F_OM_BOOKING SET " +
                                                    "MBLF_DIR          = " + "'" + "" + "'" + " , " +
                                                    "MBLF_F_NAME = " + "'" + "" + "'" + "   " +
                                                    "WHERE " +
                                                    "B_REF_NO        = " + "'" + sArg_Ref_No + "'";


            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

        public static string delete_Booking(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_BOOKING WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

        public static string delete_HBL_No(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_HOUSE_DETAIL WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

    }
}
