using System.Data.SqlClient;
using System.Data;

using F_LOGIS_CODE.CommonA;
using OMS.Form;

namespace OMS.SQL
{
    class f_om_truck_edi
    {
        public static SqlDataReader get_Truck_EDI(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_EDI WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'"; 

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static string save_Truck_EDI(Form.frmTruck_Input _frmA, string sOrder_Date, string sArg_Truck_Code)
        {
            //=====
            string sqlText = null;
            string sCHK_Bo = "", sCHK_Cu = "", sCHK_ETA = "", sCHK_Doc = "", sCHK_EM_Up = "", sCHK_EM_Down = "", sOrder_Status, sTrucking_Method = "";

            //=====
            if (_frmA.rad_Order_Regi.Checked == true)
                sOrder_Status = "오더등록";
            else
                sOrder_Status = "오더취소";

            //=====
            if ((_frmA.txt_Ship_Method.Text == "FCL" || _frmA.txt_Ship_Method.Text == "LCL" || _frmA.txt_Ship_Method.Text == "AIR") && (_frmA.txt_Ship_Type.Text == "수출"))
            {
                //=====
                if (_frmA.chk_Bo.Checked == true) sCHK_Bo = "Y";
                if (_frmA.chk_Cu.Checked == true) sCHK_Cu = "Y";
                if (_frmA.chk_ETA.Checked == true) sCHK_ETA = "Y";
                if (_frmA.chk_Doc.Checked == true) sCHK_Doc = "Y";
                if (_frmA.chk_EM_Up.Checked == true) sCHK_EM_Up = "Y";
                if (_frmA.chk_EM_Down.Checked == true) sCHK_EM_Down = "Y";

                //===== 트럭킹 FCL/LCL
                if (_frmA.rad_FCL.Checked == true)
                  sTrucking_Method = "FCL";
                else
                  sTrucking_Method = "LCL";
                

                //=====
                sqlText = "INSERT INTO F_OM_TRUCK_EDI ( B_REF_NO,      EDI_SEND_DT,      B_PICK_REQ_DT,     ABC_COMP,       SHIP_METHOD, TRUCKING_METHOD, SHIP_TYPE,     REGI_COMP, " +
                                                      " REGI_COMP_PIC, REGI_COMP_TEL,    CUST_NAME,         CUST_PIC,       CUST_TEL,    PICK_COMP,     PICK_COMP_PIC, " +
                                                      " PICK_COMP_TEL, PICK_COMP_MOBILE, PICK_REQ_TIME,     PICK_COMP_ADDR, DOWN_REQ_DT, DOWN_REQ_TIME, TARGET_NATION, " +
                                                      " HBL_NO,        CFS_PIC,          CFS_TEL,           VESS_VOYA,      ETD,         CFS_NAME,      CFS_ADDR, " +
                                                      " AIRPORT_PIC,   AIRPORT_TEL,      AIRPORT_DOWN_ADDR, CHK_BO,         CHK_CU,      CHK_ETA,       CHK_DOC, " +
                                                      " REMARK,        DOC_FILE,         STATUS,            W_ID,           W_DT,        POL,           POD, " +
                                                      " CHK_EM_UP,     CHK_EM_DOWN,      FLOGIS_TRUCK_CODE, BOOKING_NO " +
                                " ) VALUES ( " +
                                "'" + _frmA.txt_Booking_No.Text.Trim() + "'" + " , " +
                                "'" + sOrder_Date + "'" + " , " +
                                "'" + _frmA.dtm_Pick_Req_DT.Text.Replace("-", "").Trim() + "'" + " , " +
                                "'" + _frmA.cbo_ABC_Comp.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Ship_Method.Text.Trim() + "'" + " , " +
                                "'" + sTrucking_Method.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Ship_Type.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Regi_Comp.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_Regi_Comp_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Regi_Comp_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CUST_Name.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CUST_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CUST_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Pick_Comp.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Pick_Comp_PIC.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_Pick_Comp_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Pick_Comp_Mobile.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Pick_Comp_Time.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Pick_Comp_Addr.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Down_Req_DT.Text.Replace("-", "").Trim() + "'" + " , " +
                                "'" + _frmA.txt_Down_Req_Time.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Target_Nation.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_HBL_No.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CFS_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CFS_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Vess_Voya.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_ETD.Text.Replace("-", "").Trim() + "'" + " , " +
                                "'" + _frmA.txt_CFS_Name.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_CFS_Addr.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_AIRPort_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AIRPort_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AIRPort_Down_Addr.Text.Trim() + "'" + " , " +
                                "'" + sCHK_Bo + "'" + " , " +
                                "'" + sCHK_Cu + "'" + " , " +
                                "'" + sCHK_ETA + "'" + " , " +
                                "'" + sCHK_Doc + "'" + " , " +

                                "'" + _frmA.mem_Remark.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_File.Text.Trim() + "'" + " , " +
                                "'" + sOrder_Status + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + " , " +
                                "'" + _frmA.txt_POL.Text.Trim() +"'" + " , " +
                                "'" + _frmA.txt_POD.Text.Trim() + "'" + " , " +

                                "'" + sCHK_EM_Up + "'" + " , " +
                                "'" + sCHK_EM_Down + "'" + ",   " +
                                "'" + sArg_Truck_Code + "'" + " , " +
                                "'" + _frmA.txt_Exp_Booking_No.Text.Trim() + "'" + "   " +
                                " ) ";
            }

            if ((_frmA.txt_Ship_Method.Text == "LCL" || _frmA.txt_Ship_Method.Text == "AIR") && (_frmA.txt_Ship_Type.Text == "수입"))
            {
                //=====
                if (_frmA.chk_AI_Bo.Checked == true) sCHK_Bo = "Y";
                if (_frmA.chk_AI_Cu.Checked == true) sCHK_Cu = "Y";
                if (_frmA.chk_AI_ETA.Checked == true) sCHK_ETA = "Y";
                if (_frmA.chk_AI_Doc.Checked == true) sCHK_Doc = "Y";
                if (_frmA.chk_AI_EM_Up.Checked == true) sCHK_EM_Up = "Y";
                if (_frmA.chk_AI_EM_Down.Checked == true) sCHK_EM_Down = "Y";

                //===== 트럭킹 FCL/LCL
                if (_frmA.rad_AI_FCL.Checked == true)
                    sTrucking_Method = "FCL";
                else
                    sTrucking_Method = "LCL";

                //=====
                sqlText = "INSERT INTO F_OM_TRUCK_EDI ( B_REF_NO,      EDI_SEND_DT,   B_PICK_REQ_DT, ABC_COMP,          SHIP_METHOD, TRUCKING_METHOD, SHIP_TYPE,  REGI_COMP, " +
                                                      " REGI_COMP_PIC, REGI_COMP_TEL, CUST_NAME,     CUST_PIC,          CUST_TEL,    OUT_REQ_DT, OUT_REQ_TIME, " +
                                                      " TARGET_NATION, HBL_NO,        OUT_PIC,       WH_TEL,            WH_ADDR,     DOWN_COMP,  DOWN_PIC, " +
                                                      " DOWN_TEL,      DOWN_MOBILE,   DOWN_REQ_TIME, DOWN_ADDR,         CHK_BO,      CHK_CU,     CHK_ETA, " +
                                                      " CHK_DOC,       REMARK,        DOC_FILE,      STATUS,            W_ID,        W_DT,       POL, " +
                                                      " POD,           CHK_EM_UP,     CHK_EM_DOWN,   FLOGIS_TRUCK_CODE, BOOKING_NO " +
                                " ) VALUES ( " +
                                "'" + _frmA.txt_Booking_No.Text.Trim() + "'" + " , " +
                                "'" + sOrder_Date + "'" + " , " +
                                "'" + _frmA.dtm_AI_Pick_Req_DT.Text.Replace("-", "").Trim() + "'" + " , " +
                                "'" + _frmA.cbo_AI_ABC_Comp.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Ship_Method.Text.Trim() + "'" + " , " +
                                "'" + sTrucking_Method.Trim() + "'" + " , " +
                                "'" + _frmA.txt_Ship_Type.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Regi_Comp.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_AI_Regi_Comp_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Regi_Comp_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_CUST_Name.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_CUST_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_CUST_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.dtm_OUT_Req_DT.Text.Replace("-", "").Trim() + "'" + " , " +
                                "'" + _frmA.txt_OUT_Req_Time.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_AI_Target_Nation.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_HBL_No.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_OUT_PIC.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_WH_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_OUT_WH_Name.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Down_Comp.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Down_PIC.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_AI_Down_Tel.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Down_Mobile.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Down_Req_Time.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_AI_Down_Addr.Text.Trim() + "'" + " , " +
                                "'" + sCHK_Bo + "'" + " , " +
                                "'" + sCHK_Cu + "'" + " , " +
                                "'" + sCHK_ETA + "'" + " , " +

                                "'" + sCHK_Doc + "'" + " , " +
                                "'" + _frmA.mem_AI_Remark.Text.Trim() + "'" + " , " +
                                "'" + _frmA.txt_File_1.Text.Trim() + "'" + " , " +
                                "'" + sOrder_Status + "'" + " , " +
                                "'" + Common.comVarUserID + "'" + " , " +
                                "'" + Common.comVarUserDate + "'" + " , " +
                                "'" + _frmA.txt_AI_POL.Text.Trim() + "'" + " , " +

                                "'" + _frmA.txt_AI_POD.Text.Trim() + "'" + " , " +
                                "'" + sCHK_EM_Up + "'" + " , " +
                                "'" + sCHK_EM_Down + "'" + ",   " +
                                "'" + sArg_Truck_Code + "'" + " , " +
                                "'" + _frmA.txt_Imp_Booking_No.Text.Trim() + "'" + "   " +
                                " ) ";
            }

            Common.DataReaderExcInsertUpdate(sqlText);

            return "SAVE";

        }

        public static string update_Truck_EDI_Attatch_DOC(string sArg_Booking_No, string sAttatch_File_Name)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_TRUCK_EDI SET " +
                                      "CHK_DOC  = " + "'" + "Y" + "'" + " , " +
                                      "DOC_FILE = " + "'" + sAttatch_File_Name + "'" + "   " +
                                      "WHERE " +
                                      "B_REF_NO    = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string update_Truck_EDI_Cancel(string sArg_Booking_No, string sCancel_Date)
        {
            //=====
            string sqlText;

            //=====
            sqlText = "UPDATE F_OM_TRUCK_EDI SET " +
                                      "EDI_SEND_DT = " + "'" + sCancel_Date + "'" + " , " +
                                      "STATUS      = '오더취소' " + " , " +
                                      "W_ID        = " + "'" + Common.comVarUserID + "'" + " , " +
                                      "W_DT        = " + "'" + Common.comVarUserDate + "'" + "   " +
                                      "WHERE " +
                                      "B_REF_NO    = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "UPDATE";
        }

        public static string delete_Truck_EDI(string sArg_Booking_No)
        {
            //=====
            string sqlText = null;

            //=====
            sqlText = "DELETE FROM F_OM_TRUCK_EDI WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            Common.DataReaderExcInsertUpdate(sqlText);

            return "DELETE";

        }

        public static SqlDataReader check_Truck_EDI_Order_Cancle(string sArg_Booking_No)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_EDI WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'" + " AND STATUS = '오더취소완료'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;
        }

        public static SqlDataReader check_Truck_EDI(string sArg_Booking_No)
        {
            //=====
            string sqlText = "";

            //=====
            sqlText = "SELECT * FROM F_OM_TRUCK_EDI WHERE B_REF_NO = " + "'" + sArg_Booking_No + "'";

            SqlDataReader dr = Common.DataReaderConnectExcute(sqlText);

            return dr;

        }
    }
}
