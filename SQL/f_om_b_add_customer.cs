using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Data;
using System.Data.SqlClient;
using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    // Create Date : 2016-06-03 Create By 김도연 
    class f_om_b_add_customer
    {
        public static DataTable get_booking_code()
        {
            //=====
            DataTable dt_1 = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_OM_B_ADD_CUSTOMER";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_1.Clear();
            dt_1.Load(dr);

            return dt_1;
        }

        public static DataTable get_booking_code(string sArg_B_REF_NO)
        {
            //=====
            DataTable dt_1 = new DataTable();
            string sqlText = null;

            sqlText = "SELECT * FROM F_OM_B_ADD_CUSTOMER WHERE B_REF_NO = '" + sArg_B_REF_NO + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            dt_1.Clear();
            dt_1.Load(dr);

            return dt_1;
        }

        public static string save_Booking(Form.frmBookingInput frmA, string sArg_Booking_No, string sArg_Source_ID, string sArg_Close_Flag, string sArg_Save_Mode)
        {
            Form.frmBookingInput _frm = frmA as frmBookingInput;

            //=====
            string sqlText = null;
            sqlText = "INSERT INTO F_OM_B_ADD_CUSTOMER " +
                      "(B_REF_NO, CNEE_CODE, CNEE_NAME, INV_NO, WORK_1, WORK_2, WORK_3, C_AGENT_1, C_AGENT_2, C_AGENT_3, C_AGENT_4, C_AGENT_5) " +
                      " VALUES ( " +
                      "'" + sArg_Booking_No + "'" + " , " +
                      "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_1.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_2.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_3.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_1.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_2.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_3.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_4.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_5.Text.Trim() + "'" +
                      " ) ";
            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Booking_SI(Form.frmBookingInput_SI frmA, string sArg_Booking_No, string sArg_Source_ID, string sArg_Close_Flag, string sArg_Save_Mode)
        {
            Form.frmBookingInput_SI _frm = frmA as frmBookingInput_SI;

            //=====
            string sqlText = null;
            sqlText = "INSERT INTO F_OM_B_ADD_CUSTOMER " +
                      "(B_REF_NO, CNEE_CODE, CNEE_NAME, INV_NO, WORK_1, WORK_2, WORK_3, C_AGENT_1, C_AGENT_2, C_AGENT_3, C_AGENT_4, C_AGENT_5) " +
                      " VALUES ( " +
                      "'" + sArg_Booking_No + "'" + " , " +
                      "'" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_1.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_2.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_Work_3.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_1.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_2.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_3.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_4.Text.Trim() + "'" + " , " +
                      "'" + _frm.txt_C_Agent_5.Text.Trim() + "'" +
                      " ) ";
            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string save_Booking(string sArg_Booking_No,
                                          string sArg_C_Agent_1, string sArg_C_Agent_2, string sArg_C_Agent_3, string sArg_C_Agent_4, string sArg_C_Agent_5)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "INSERT INTO F_OM_B_ADD_CUSTOMER(B_REF_NO, C_AGENT_1, C_AGENT_2, C_AGENT_3, C_AGENT_4, C_AGENT_5 " +
                                      " ) VALUES ( " +
                                      "'" + sArg_Booking_No + "'" + " , " +
                                      "'" + sArg_C_Agent_1 + "'" + " , " +
                                      "'" + sArg_C_Agent_2 + "'" + " , " +
                                      "'" + sArg_C_Agent_3 + "'" + " , " +
                                      "'" + sArg_C_Agent_4 + "'" + " , " +
                                      "'" + sArg_C_Agent_5 + "'" + "   " +
                                      " ) ";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";
        }

        public static string update_booking_code(Form.frmBookingInput frmA, string sArg_Booking_No)
        {
            //=====
            Form.frmBookingInput _frm = frmA as frmBookingInput;

            //=====
            string sqlText = null;

            sqlText = "UPDATE F_OM_B_ADD_CUSTOMER SET " +
                      "CNEE_CODE = '" + _frm.pop_Cnee.Text.Trim() + "'" + " , " +
                      "CNEE_NAME = '" + _frm.txt_Cnee_Name.Text.Trim() + "'" + " , " +
                      "INV_NO = '" + _frm.txt_Inv_Number.Text.Trim() + "'" + " , " +
                      "WORK_1 = '" + _frm.txt_Work_1.Text.Trim() + "'" + " , " +
                      "WORK_2 = '" + _frm.txt_Work_2.Text.Trim() + "'" + " , " +
                      "WORK_3 = '" + _frm.txt_Work_3.Text.Trim() + "'" +
                      "C_AGENT_1 = '" + _frm.txt_C_Agent_1.Text.Trim() + "'" + " , " +
                      "C_AGENT_2 = '" + _frm.txt_C_Agent_2.Text.Trim() + "'" + " , " +
                      "C_AGENT_3 = '" + _frm.txt_C_Agent_3.Text.Trim() + "'" + " , " +
                      "C_AGENT_4 = '" + _frm.txt_C_Agent_4.Text.Trim() + "'" + " , " +
                      "C_AGENT_5 = '" + _frm.txt_C_Agent_5.Text.Trim() + "'" +
                      " WHERE " +
                      " B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";

        }

        public static string update_Booking_Add_Customer(string sArg_Booking_No, 
                                                         string sArg_C_Agent_1, string sArg_C_Agent_2, string sArg_C_Agent_3, string sArg_C_Agent_4,  string sArg_C_Agent_5)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "UPDATE F_OM_B_ADD_CUSTOMER SET " +
                                      " C_AGENT_1 = " + "'" + sArg_C_Agent_1 + "'" + " , " +
                                      " C_AGENT_2 = " + "'" + sArg_C_Agent_2 + "'" + " , " +
                                      " C_AGENT_3 = " + "'" + sArg_C_Agent_3 + "'" + " , " +
                                      " C_AGENT_4 = " + "'" + sArg_C_Agent_4 + "'" + " , " +
                                      " C_AGENT_5 = " + "'" + sArg_C_Agent_5 + "'" + "   " +
                                      " WHERE " +
                                      " B_REF_NO  = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            //=====
            return "UPDATE";
        }

        public static string delete_booking_code(string sArg_B_REF_NO)
        {
            //=====
            string sqlText = null;
            sqlText = "DELETE FROM F_OM_B_ADD_CUSTOMER WHERE B_REF_NO = '" + sArg_B_REF_NO + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";
        }

    }
}
