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
    public class f_sl_cop_car_sub
    {

        public static SqlDataReader get_Max_Nu_KM(string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT  MAX (CONVERT (FLOAT, DEST_NU_KM)) AS DEST_NU_KM FROM F_SL_COP_CAR_ARR_SUB WHERE " + 
                                                                 " CAR_REG_NO = '" + sArg_Car_Reg_No + "'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Max_Nu_KM(string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            //===== 이전 날짜 중 가장 가까운 날짜이면서 seq가 가장 큰 것.
            string sqlText = null;

            sqlText = " SELECT  * FROM f_sl_cop_car_arr_sub AS f_sl_cop_car_arr_sub_2 " +
                             "  WHERE  (op_date = " +
                                     " (SELECT  MAX(CONVERT(FLOAT, op_date)) AS OP_DATE FROM  f_sl_cop_car_arr_sub AS f_sl_cop_car_arr_sub_1 " +
                                     "  WHERE  (op_date < '" + sArg_OP_Date + "') AND (car_reg_no = '" + sArg_Car_Reg_No + "'))) " +
                             "  AND "       +
                             " ( seq =    " +
                                    " (SELECT  MAX(CONVERT(FLOAT, seq)) AS seq  FROM   f_sl_cop_car_arr_sub AS f_sl_cop_car_arr_sub_2 " +
                                    " WHERE  (op_date = " +
                                           " (SELECT  MAX(CONVERT(FLOAT, op_date)) AS OP_DATE  FROM  f_sl_cop_car_arr_sub AS f_sl_cop_car_arr_sub_1 " +
                                           "  WHERE  (op_date < '" + sArg_OP_Date + "') AND (car_reg_no = '" + sArg_Car_Reg_No + "'))))) AND (car_reg_no = '" + sArg_Car_Reg_No + "')";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Dest_Nu_KM(string sArg_Car_Reg_No, string sArg_Seq, string sArg_OP_Date)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT  * FROM F_SL_COP_CAR_ARR_SUB WHERE " +
                                                                 " SEQ = '" + sArg_Seq + "'" + " AND " +
                                                                 " CAR_REG_NO = '" + sArg_Car_Reg_No + "'" + " AND " +
                                                                 " OP_DATE    = '" + sArg_OP_Date + "'";
            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub(string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE = " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" +
                      " ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub(string sArg_OP_Date, string sArg_OP_Classification, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE           = " + "'" + sArg_OP_Date + "'" + " AND " +
                      " OP_CLASSIFICATION = " + "'" + sArg_OP_Classification + "'" + " AND " +
                      " CAR_REG_NO        = " + "'" + sArg_Car_Reg_No + "'" +
                      " ORDER BY SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        

        public static SqlDataReader get_Cop_Car_Sub(string sArg_OP_Date1, string sArg_OP_Date2, string sArg_OP_ID, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE BETWEEN " + "'" + sArg_OP_Date1 + "'" + " AND " + "'" + sArg_OP_Date2 + "'" + " AND " +
                      " OP_ID LIKE " + "'%" + sArg_OP_ID + "%'" + " AND " + 
                      " CAR_REG_NO LIKE " + "'%" + sArg_Car_Reg_No + "%'" +
                      " ORDER BY OP_DATE DESC, SEQ DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub(string sArg_OP_Date1, string sArg_OP_Date2, string sArg_OP_ID, string sArg_OP_Classification, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE          BETWEEN " + "'" + sArg_OP_Date1 + "'" + " AND " + "'" + sArg_OP_Date2 + "'" + " AND " +
                      " OP_ID               LIKE " + "'%" + sArg_OP_ID + "%'" + " AND " +
                      " OP_CLASSIFICATION   LIKE " + "'%" + sArg_OP_Classification + "%'" + " AND " +
                      " CAR_REG_NO          LIKE " + "'%" + sArg_Car_Reg_No + "%'" +
                      " ORDER BY OP_DATE ASC, SEQ DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub_Next(string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE > " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" +
                      " ORDER BY OP_DATE, SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub_Next(string sArg_OP_Date, string sArg_Car_Reg_No, string sArg_SEQ)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " ( OP_DATE > " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" +")" + " OR " +
                      " ( OP_DATE >= " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" + " AND " + "SEQ > " + "'" + sArg_SEQ + "'" + ")"+
                      " ORDER BY OP_DATE, SEQ ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car_Sub_Prev(string sArg_OP_Date, string sArg_Car_Reg_No, string sArg_SEQ)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " ( OP_DATE < " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" + ")" + " OR " +
                      " ( OP_DATE <= " + "'" + sArg_OP_Date + "'" + " AND " + " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" + " AND " + "SEQ < " + "'" + sArg_SEQ + "'" + ")" +
                      " ORDER BY OP_DATE DESC, SEQ DESC ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader save_Cop_Car_Sub(int sArg_SEQ,          string sArg_OP_Date,          string sArg_Car_Reg_No, string sArg_Cust_ID,    
                                                     string sArg_Cust_Name, string  sArg_OP_ID,           string sArg_OP_Name,    string sArg_OP_Classification,
                                                     string sArg_Dest,      string sArg_Start_Dest_Nu_Km, string sArg_Dest_Nu_Km, string sArg_Remark    )
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_COP_CAR_ARR_SUB " +
                     "( SEQ, OP_DATE, CAR_REG_NO, CUST_ID, CUST_NAME, OP_ID, OP_NAME, OP_CLASSIFICATION, DEST, START_DEST_NU_KM, DEST_NU_KM, REMARK, W_ID, W_DT ) " +
                     " VALUES (" +
                     "'" + sArg_SEQ     + "'" + " , " +
                     "'" + sArg_OP_Date + "'" + " , " +
                     "'" + sArg_Car_Reg_No + "'" + " , " +
                     "'" + sArg_Cust_ID + "'" + " , " +
                     "'" + sArg_Cust_Name + "'" + " , " +
                     "'" + sArg_OP_ID + "'" + " , " +
                     "'" + sArg_OP_Name + "'" + " , " +
                     "'" + sArg_OP_Classification + "'" + " , " +
                     "'" + sArg_Dest + "'" + " , " +
                     "'" + sArg_Start_Dest_Nu_Km + "'" + " , " +
                     "'" + sArg_Dest_Nu_Km + "'" + " , " +
                     "'" + sArg_Remark + "'" + " , " +
                     "'" + Common.comVarUserID+ "'" + " , " +
                     "'" + Common.comVarUserDate + "'" +
                     ") ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string update_Cop_Car_Sub(string sArg_SEQ,       string sArg_OP_Date,         string sArg_Car_Reg_No, string sArg_Cust_ID,
                                                string sArg_Cust_Name, string sArg_OP_Id,           string sArg_OP_Name,    string sArg_OP_Classification, 
                                                string sArg_Dest,      string sArg_St_Dest_Nu_Km,   string sArg_Dest_Nu_Km, string sArg_Remark)
        {
            //=====
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR_ARR_SUB SET " +
                    " CUST_ID           = " + "'" + sArg_Cust_ID + "'" + ", " +
                    " CUST_NAME         = " + "'" + sArg_Cust_Name + "'" + ", " +
                    " OP_ID             = " + "'" + sArg_OP_Id + "'" + ", " +
                    " OP_NAME           = " + "'" + sArg_OP_Name + "'" + ", " +
                    " OP_CLASSIFICATION = " + "'" + sArg_OP_Classification + "'" + ", " +
                    " DEST              = " + "'" + sArg_Dest + "'" + ", " +
                    " START_DEST_NU_KM  = " + "'" + sArg_St_Dest_Nu_Km + "'" + ", " +
                    " DEST_NU_KM        = " + "'" + sArg_Dest_Nu_Km + "'" + ", " +
                    " REMARK            = " + "'" + sArg_Remark + "'" + ", " +
                    " W_DT              = " + "'" + Common.comVarUserDate + "'" +
                    " WHERE " +
                    " SEQ               = " + "'" + sArg_SEQ + "'" + " AND " +
                    " OP_DATE           = " + "'" + sArg_OP_Date + "'" + " AND " +
                    " CAR_REG_NO        = " + "'" + sArg_Car_Reg_No + "'" + " AND " +
                    " W_ID              = " + "'" + Common.comVarUserID + "'";


            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }

        public static string update_Cop_Car_Sub_Next_SEQ(string sArg_SEQ, string sArg_Start_Dest_Nu_Km, string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            //=====
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR_ARR_SUB SET " +
                    " START_DEST_NU_KM    = " + "'" + sArg_Start_Dest_Nu_Km + "'"  +
                    " WHERE " +
                    " OP_DATE    = " + "'" + sArg_OP_Date + "'" + " AND " +
                    " CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'" + " AND " +
                    " SEQ       = " + "'" + sArg_SEQ + "'";


            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }

        public static string delete_Cop_Car_Sub(string sArg_Seq, string sArg_OP_Date, string sArg_OP_Classification, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = " DELETE FROM F_SL_COP_CAR_ARR_SUB WHERE " +
                                                        " SEQ               = '" + sArg_Seq + "'" + " AND " +
                                                        " OP_DATE           = '" + sArg_OP_Date + "'" + " AND " +
                                                        " OP_CLASSIFICATION = '" + sArg_OP_Classification + "'" + " AND " +
                                                        " CAR_REG_NO        = '" + sArg_Car_Reg_No+"'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return "Delete";
        }


        

    }
}
