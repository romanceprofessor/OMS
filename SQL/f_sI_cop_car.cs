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
    public class f_sl_cop_car
    {
        //Car_Sch
        /// /////////////////////////////////////////////////////////////////////
        public static SqlDataReader get_Cop_Car()
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Cop_Car(string sArg_Date1, string sArg_Date2, string sArg_Car_Reg_No)
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN WHERE OP_DATE BETWEEN " + sArg_Date1 + " AND " + sArg_Date2 + " AND CAR_REG_NO = " + "'" + sArg_Car_Reg_No + "'";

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
            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN where op_Date BETWEEN '" + sStart_Date + "' and '" + sEnd_Date + "'";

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
            sqlText = "SELECT * FROM F_SL_COP_CAR_ARR_MAIN where op_Date = '" + sStart_Date + "'";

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

        public static string update_Cop_Car_Main(string sArg_OP_Date, string sArg_Car_Reg_No, string sArg_OP_Id, string sArg_OP_Name, string sArg_Dest)
        {
            //=====
            string sqlTxt = "";
            sqlTxt = "UPDATE F_SL_COP_CAR_ARR_MAIN SET " +
                    " OP_ID " + " = " + "'" + sArg_OP_Id + "'" + ", " +
                    " OP_NAME " + " = " + "'" + sArg_OP_Name + "'" + ", " +
                    " DEST " + " = " + "'" + sArg_Dest + "'" + ", " +
                    " W_ID " + " = " + "'" + Common.comVarUserID+ "'" + ", " +
                    " W_DT " + " = " + "'" + Common.comVarUserDate + "'" +
                    " WHERE " +
                    " OP_DATE " + " = " + "'" + sArg_OP_Date + "'" + " AND " +
                    " CAR_REG_NO " + " = " + "'" + sArg_Car_Reg_No + "'";



            Common.DataReaderExcInsertUpdate(sqlTxt);

            return "SAVE";
        }
        /// Car_Sub
        /// //////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// 
        public static SqlDataReader get_Cop_Car_Sub(string sArg_OP_Date1, string sArg_OP_Date2, string sArg_OP_ID)
        {
            //=====
            string sqlText = null;

            sqlText = " SELECT * FROM F_SL_COP_CAR_ARR_SUB " +
                      " WHERE " +
                      " OP_DATE BETWEEN " + "'" + sArg_OP_Date1 + "'" + " AND " + "'" + sArg_OP_Date2 + "'" + " AND " +" OP_ID LIKE " + "'%" + sArg_OP_ID + "%'"+
                      " ORDER BY SEQ, OP_DATE ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Sub_Cop_Car(string sArg_OP_Date, string sArg_Car_Reg_No)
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


        public static SqlDataReader save_Cop_Car_Sub(string sArg_OP_Date,       string sArg_Car_Reg_No,     string sArg_Cust_ID,    
                                                     string sArg_Cust_Name,     string  sArg_OP_ID,         string sArg_OP_Name,
                                                     string sArg_Dest,          string sArg_Dest_Nu_Km,     string sArg_Remark    )
        {
            //=====
            string sqlText = null;

            sqlText = "INSERT INTO F_SL_COP_CAR_ARR_SUB " +
                     "( SEQ, OP_DATE, CAR_REG_NO, CUST_ID, CUST_NAME, OP_ID, OP_NAME, DEST, DEST_NU_KM, REMARK, W_ID, W_DT ) " +
                     " SELECT " +
                     "MAX(SEQ)+1" + " , " +
                     "'" + sArg_OP_Date + "'" + " , " +
                     "'" + sArg_Car_Reg_No + "'" + " , " +
                     "'" + sArg_Cust_ID + "'" + " , " +
                     "'" + sArg_Cust_Name + "'" + " , " +
                     "'" + sArg_OP_ID + "'" + " , " +
                     "'" + sArg_OP_Name + "'" + " , "+
                     "'" + sArg_Dest + "'" + " , " +
                     "'" + sArg_Dest_Nu_Km + "'" + " , " +
                     "'" + sArg_Remark + "'" + " , " +
                     "'" + Common.comVarUserID+ "'" + " , " +
                     "'" + Common.comVarUserDate + "'" +
                     " FROM F_SL_COP_CAR_ARR_SUB ";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }


        public static string delete_Cop_Car_Sub(string sArg_Seq)
        {
            //=====
            string sqlText = null;

            sqlText = " DELETE FROM F_SL_COP_CAR_ARR_SUB WHERE SEQ = '" + sArg_Seq + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return "Delete";
        }


        /// //////////////////////////////////////////////////////////////////////////////////////////////////////////////////

        //car


        public static string get_Car_Type(string sArg_Car_Id)
        {
            //=====
            string sqlText = null;
            string sCar_Reg_No = "";

            sqlText = "SELECT CAR_REG_NO_1 FROM F_SL_COP_CAR WHERE CAR_ID = '" + sArg_Car_Id + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            if (dr.HasRows)
            {
                dr.Read();
                sCar_Reg_No = dr["car_reg_no_1"].ToString().Trim();
            }
            else
            {
                sCar_Reg_No = "";
            }

            return sCar_Reg_No;
        }


        /// //////////////////////////////////////////////////////////////////////////////////////////////////////////////////

        public static SqlDataReader get_Car_Id()    //arrange
        {
            //=====
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR " ;

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        //public static string get_Car_Type(string sArg_Car_Id)   
        //{
        //    //=====
        //    string sqlText = null;
        //    string sCar_Reg_No = "";

        //    sqlText = "SELECT CAR_REG_NO_1 FROM F_SL_COP_CAR WHERE CAR_ID = '" + sArg_Car_Id + "'";

        //    SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

        //    if (dr.HasRows)
        //    {
        //        dr.Read();
        //        sCar_Reg_No = dr["car_reg_no_1"].ToString().Trim();
        //    }
        //    else
        //    {
        //        sCar_Reg_No = "";
        //    }

        //    return sCar_Reg_No;
        //}

        public static SqlDataReader get_Cop_Car_Input(string sArg_Date1, string sArg_Date2)   //arrange
        {
            //=====
            DataTable dt_1 = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR_INPUT WHERE ( OP_DATE_1 BETWEEN " + sArg_Date1 + " AND " + sArg_Date2 + " OR " +
                                                        " OP_DATE_2 BETWEEN " + sArg_Date1 + " AND " + sArg_Date2 + " ) " + " AND " +
                                                         "W_ID " + " = " + "'" + Common.comVarUserID + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader get_Check_Car(string sArg_Car_Id, string sArg_Date1, string sArg_Date2)   //arrange
        {
            //=====
            DataTable dt_1 = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_SL_COP_CAR_INPUT WHERE ( '" + sArg_Date1 + "' BETWEEN OP_DATE_1 AND OP_DATE_2 ) AND ( CAR_ID = '" + sArg_Car_Id + "' ) OR" + //AND ( OP_ID =  '" + sArg_OP_Id + "' ) 
                                                             "( '" + sArg_Date2 + "' BETWEEN OP_DATE_1 AND OP_DATE_2 ) AND ( CAR_ID = '" + sArg_Car_Id + "' )";     //AND ( OP_ID =  '" + sArg_OP_Id + "' ) 

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        

        

        //public static SqlDataReader get_Check_Car(string sArg_Car_Id, string sArg_Date1, string sArg_Date2)
        //{
        //    //=====
        //    DataTable dt_1 = new DataTable();
        //    string sqlText = null;

        //    sqlText = "SELECT * FROM F_SL_COP_CAR_INPUT WHERE ( " + sArg_Date1 + " BETWEEN OP_DATE_1 AND OP_DATE_2 ) AND ( OP_ID =  '" + sArg_OP_Id + "' ) AND ( CAR_ID = '" + sArg_Car_Id + "' ) OR" +
        //                                                     "( " + sArg_Date2 + " BETWEEN OP_DATE_1 AND OP_DATE_2 ) AND ( OP_ID =  '" + sArg_OP_Id + "' ) AND ( CAR_ID = '" + sArg_Car_Id + "' )";

        //    SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

        //    return dr;
        //}



        //public static string save_Cop_Car(string sArg_Car_Id,      string sArg_Car_Type,      string sArg_Cust_Id, 
        //                                  string sArg_Cust_Name,     string sArg_Dat1,          string sArg_Date2, 
        //                                  string sArg_OP_Object,     string sArg_With_Man_Id,   string sArg_With_Man_Name)
        //{
        //    //=====
        //    string sqlText = null;

        //    //sqlText = "INSERT INTO F_SL_COP_CARD " +
        //    //         "( SEQ, ISS_DATE, CUST_ID, COP_NAME, COP_PIC, COP_USE, AMOUNT, USE_REASON, W_ID, W_NAME, W_DT ) " +
        //    //         " SELECT " +
        //    //         "MAX(SEQ)+1" + " , " +
        //    //         "'" + sArg_Date + "'" + " , " +
        //    //         "'" + sArg_Cust_Id + "'" + " , " +
        //    //         "'" + sArg_Cop_Name + "'" + " , " +
        //    //         "'" + sArg_Cop_Pic + "'" + " , " +
        //    //         "'" + sArg_Cop_Use + "'" + " , " +
        //    //         "'" + sArg_Amount + "'" + " , " +
        //    //         "'" + sArg_Use_Reason + "'" + " , " +
        //    //         "'" + Common.comVarUserID + "'" + " , " +
        //    //         "'" + Common.comVarUser_K_Name + "'" + " , " +
        //    //         "'" + Common.comVarUserDate + "'" + 
        //    //         "FROM F_SL_COP_CARD ";


        //    Common.DataReaderExcInsertUpdate(sqlText);

        //    return "Save";
        //}

        //public static string update_Cop_Car(string sArg_Seq, string sArg_Date, string sArg_Cust_Id, string sArg_Cop_Name, string sArg_Cop_Pic, string sArg_Cop_Use, string sArg_Amount, string sArg_Use_Reason)
        //{
        //    string sqlTxt = "";
        //    sqlTxt = "UPDATE F_SL_COP_CARD SET " +
        //            " ISS_DATE " + " = " + "'" + sArg_Date + "'" + ", " +
        //            " CUST_ID " + " = " + "'" + sArg_Cust_Id + "'" + ", " +
        //            " COP_NAME " + " = " + "'" + sArg_Cop_Name + "'" + ", " +
        //            " COP_PIC " + " = " + "'" + sArg_Cop_Pic + "'" + ", " +
        //            " COP_USE " + " = " + "'" + sArg_Cop_Use + "'" + ", " +
        //            " AMOUNT " + " = " + "'" + sArg_Amount + "'" + ", " +
        //            " USE_REASON " + " = " + "'" + sArg_Use_Reason + "'" + ", " +
        //            " W_ID " + " = " + "'" + Common.comVarUserID + "'" + ", " +
        //            " W_NAME " + " = " + "'" + Common.comVarUser_K_Name + "'" + ", " +
        //            " W_DT " + " = " + "'" + Common.comVarUserDate + "'" +
        //            " WHERE "    +
        //            " SEQ " + " = " + "'" + sArg_Seq + "'";



        //    Common.DataReaderExcInsertUpdate(sqlTxt);

        //    return "SAVE";
        //}

        //public static string delete_Cop_Car(string sAgr_Seq)
        //{

        //    string sqlText = "";
        //    sqlText="DELETE FROM F_SL_COP_CARD WHERE SEQ= '" + sAgr_Seq + "'";

        //    Common.DataReaderExcInsertUpdate(sqlText);

        //    return "Delete";
        //}

    }
}
