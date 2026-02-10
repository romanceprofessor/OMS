using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Xml;
using System.IO;

using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmTruck_Input : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable _tbl_1 = new DataTable();        

        public frmTruck_Input()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable();
            grd_List_1.DataSource = CreateTable_1();
            
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("unit", typeof(string));
            _tbl.Columns.Add("horizontal", typeof(string));
            _tbl.Columns.Add("vertical", typeof(string));
            _tbl.Columns.Add("height", typeof(string));
            _tbl.Columns.Add("qty", typeof(string));
            _tbl.Columns.Add("wt", typeof(string));
            _tbl.Columns.Add("size", typeof(string));
            
            return _tbl;
        }

        private DataTable CreateTable_1()
        {
            //=====
            _tbl_1.Columns.Add("unit", typeof(string));
            _tbl_1.Columns.Add("horizontal", typeof(string));
            _tbl_1.Columns.Add("vertical", typeof(string));
            _tbl_1.Columns.Add("height", typeof(string));
            _tbl_1.Columns.Add("qty", typeof(string));
            _tbl_1.Columns.Add("wt", typeof(string));
            _tbl_1.Columns.Add("size", typeof(string));

            return _tbl_1;
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1 = null, dr_2 = null;
            string sTruck_Code;

            //=====
            if (cbo_Truck_Code.Text == "ABC로지스")
                sTruck_Code = "ABC008";
            else if (cbo_Truck_Code.Text == "원더로지스")
                sTruck_Code = "WON189";
            else
                sTruck_Code = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            FormClear();

            //=====
            dr_2 = f_om_truck_rcv_main.get_Truck_RCV_Main(txt_Booking_No.Text.Trim());
            if(dr_2.HasRows)
            {
                dr_2.Read();
                txt_ABC_Order_No.Text = dr_2["T_ORDER_NO"].ToString().Trim();
            }
            dr_2.Close();

            //=====
            dr_1 = f_om_truck_edi.get_Truck_EDI(txt_Booking_No.Text.Trim());
            if (dr_1.HasRows)
            {
                //===== 이미 전송한 EDI data 가져오기
                sub_Get_Truck_EDI(dr_1);
            }
            else
            {
                //===== Booking Data 에서 data 가져오기
                sub_Get_Booking_Data(txt_Booking_No.Text, sTruck_Code);

            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void sub_Get_Truck_EDI(SqlDataReader sArg_dr_1)
        {
            //=====
            int iRowHandle;

            //=====
            SqlDataReader dr_2 = null;

            //=====
            sArg_dr_1.Read();

            //=====
            txt_Status.Text = sArg_dr_1["STATUS"].ToString().Trim();

            if (sArg_dr_1["STATUS"].ToString().Trim() == "오더등록")
            {
                rad_Order_Regi.Checked = true; rad_Order_Cancel.Checked = false;
                txt_Booking_No.ForeColor = Color.Blue; txt_Ship_Method.ForeColor = Color.Blue; txt_Ship_Type.ForeColor = Color.Blue; txt_SHPR_CNEE.ForeColor = Color.Blue;
            }

            if (sArg_dr_1["STATUS"].ToString().Trim() == "오더취소")
            {
                rad_Order_Regi.Checked = false; rad_Order_Cancel.Checked = true;
                txt_Booking_No.ForeColor = Color.Red; txt_Ship_Method.ForeColor = Color.Red; txt_Ship_Type.ForeColor = Color.Red; txt_SHPR_CNEE.ForeColor = Color.Red;
            }

            if (txt_Ship_Type.Text == "수입")
                tab_Main.SelectedTabPage = tab_2;
            else
                tab_Main.SelectedTabPage = tab_1;

            if ((txt_Ship_Method.Text == "FCL" || txt_Ship_Method.Text == "LCL" || txt_Ship_Method.Text == "AIR") && txt_Ship_Type.Text == "수출")
            {
                //===== LCL 또는 AIR 이면서 수출인 경우

                switch (sArg_dr_1["TRUCKING_METHOD"].ToString().Trim())
                {
                    case "FCL": rad_FCL.Checked = true; rad_LCL.Checked = false; break;
                    case "LCL": rad_FCL.Checked = false; rad_LCL.Checked = true; break;
                    default: rad_FCL.Checked = false; rad_LCL.Checked = true; break;
                }

                dtm_Pick_Req_DT.Text = sArg_dr_1["B_PICK_REQ_DT"].ToString().Trim();
                cbo_ABC_Comp.Text = sArg_dr_1["ABC_COMP"].ToString().Trim();
                txt_Regi_Comp.Text = sArg_dr_1["REGI_COMP"].ToString().Trim();
                txt_Regi_Comp_PIC.Text = sArg_dr_1["REGI_COMP_PIC"].ToString().Trim();
                txt_Regi_Comp_Tel.Text = sArg_dr_1["REGI_COMP_TEL"].ToString().Trim();

                txt_CUST_Name.Text = sArg_dr_1["CUST_NAME"].ToString().Trim();
                txt_CUST_PIC.Text = sArg_dr_1["CUST_PIC"].ToString().Trim();
                txt_CUST_Tel.Text = sArg_dr_1["CUST_TEL"].ToString().Trim();

                txt_POL.Text = sArg_dr_1["POL"].ToString().Trim();
                txt_POD.Text = sArg_dr_1["POD"].ToString().Trim();

                dtm_Pick_Req_DT.Text = sArg_dr_1["B_PICK_REQ_DT"].ToString().Trim();
                txt_Pick_Comp.Text = sArg_dr_1["PICK_COMP"].ToString().Trim();
                txt_Pick_Comp_PIC.Text = sArg_dr_1["PICK_COMP_PIC"].ToString().Trim();
                txt_Pick_Comp_Tel.Text = sArg_dr_1["PICK_COMP_TEL"].ToString().Trim();
                txt_Pick_Comp_Mobile.Text = sArg_dr_1["PICK_COMP_MOBILE"].ToString().Trim();
                txt_Pick_Comp_Time.Text = sArg_dr_1["PICK_REQ_TIME"].ToString().Trim();
                txt_Pick_Comp_Addr.Text = sArg_dr_1["PICK_COMP_ADDR"].ToString().Trim();

                txt_Down_Req_DT.Text = sArg_dr_1["DOWN_REQ_DT"].ToString().Trim();
                txt_Down_Req_Time.Text = sArg_dr_1["DOWN_REQ_TIME"].ToString().Trim();
                txt_Target_Nation.Text = sArg_dr_1["TARGET_NATION"].ToString().Trim();
                txt_HBL_No.Text = sArg_dr_1["HBL_NO"].ToString().Trim();

                if ((txt_Ship_Method.Text == "FCL" || txt_Ship_Method.Text == "LCL") && txt_Ship_Type.Text == "수출")
                {
                    //=====
                    txt_Exp_Booking_No.Text = sArg_dr_1["BOOKING_NO"].ToString().Trim();

                    txt_CFS_PIC.Enabled = true; txt_CFS_PIC.BackColor = Color.White;
                    txt_CFS_Tel.Enabled = true; txt_CFS_Tel.BackColor = Color.White;
                    txt_Vess_Voya.Enabled = true; txt_Vess_Voya.BackColor = Color.White;
                    txt_ETD.Enabled = true; txt_ETD.BackColor = Color.White;
                    txt_CFS_Name.Enabled = true; txt_CFS_Name.BackColor = Color.White;
                    txt_CFS_Addr.Enabled = true; txt_CFS_Addr.BackColor = Color.White;
                    txt_CFS_PIC.Text = sArg_dr_1["CFS_PIC"].ToString().Trim();
                    txt_CFS_Tel.Text = sArg_dr_1["CFS_TEL"].ToString().Trim();
                    txt_Vess_Voya.Text = sArg_dr_1["VESS_VOYA"].ToString().Trim();
                    txt_ETD.Text = Common.convert_8_DateTime(sArg_dr_1["ETD"].ToString().Trim());
                    txt_CFS_Name.Text = sArg_dr_1["CFS_NAME"].ToString().Trim();
                    txt_CFS_Addr.Text = sArg_dr_1["CFS_ADDR"].ToString().Trim();

                    //=====
                    txt_AIRPort_PIC.Enabled = false; txt_AIRPort_PIC.BackColor = Color.FromArgb(224, 224, 224);
                    txt_AIRPort_Tel.Enabled = false; txt_AIRPort_Tel.BackColor = Color.FromArgb(224, 224, 224);
                    txt_AIRPort_Down_Addr.Enabled = false; txt_AIRPort_Down_Addr.BackColor = Color.FromArgb(224, 224, 224);
                }

                if (txt_Ship_Method.Text == "AIR" && txt_Ship_Type.Text == "수출")
                {
                    //=====
                    txt_AIRPort_PIC.Enabled = true; txt_AIRPort_PIC.BackColor = Color.White;
                    txt_AIRPort_Tel.Enabled = true; txt_AIRPort_Tel.BackColor = Color.White;
                    txt_AIRPort_Down_Addr.Enabled = true; txt_AIRPort_Down_Addr.BackColor = Color.White;

                    txt_AIRPort_PIC.Text = sArg_dr_1["AIRPORT_PIC"].ToString().Trim();
                    txt_AIRPort_Tel.Text = sArg_dr_1["AIRPORT_TEL"].ToString().Trim();
                    txt_AIRPort_Down_Addr.Text = sArg_dr_1["AIRPORT_DOWN_ADDR"].ToString().Trim();

                    //=====
                    txt_CFS_PIC.Enabled = false; txt_CFS_PIC.BackColor = Color.FromArgb(224, 224, 224);
                    txt_CFS_Tel.Enabled = false; txt_CFS_Tel.BackColor = Color.FromArgb(224, 224, 224);
                    txt_Vess_Voya.Enabled = false; txt_Vess_Voya.BackColor = Color.FromArgb(224, 224, 224);
                    txt_ETD.Enabled = false; txt_ETD.BackColor = Color.FromArgb(224, 224, 224);
                    txt_CFS_Name.Enabled = false; txt_CFS_Name.BackColor = Color.FromArgb(224, 224, 224);
                    txt_CFS_Addr.Enabled = false; txt_CFS_Addr.BackColor = Color.FromArgb(224, 224, 224);
                }

                //=====
                dr_2 = f_om_truck_dim.get_Truck_DIM(txt_Booking_No.Text.Trim());
                if(dr_2.HasRows)
                {
                    while(dr_2.Read())
                    {
                        grd_List_View.AddNewRow();
                        iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                        grd_List_View.SetRowCellValue(iRowHandle, "unit", dr_2["UNIT"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "horizontal", dr_2["HORIZONTAL"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "vertical", dr_2["VERTICAL"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "height", dr_2["HEIGHT"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "qty", dr_2["QTY"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "wt", dr_2["WT"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "size", dr_2["SIZE"].ToString().Trim());
                    }
                }
                dr_2.Close();
                grd_List_View.RefreshData();

                //=====
                if (sArg_dr_1["CHK_BO"].ToString() == "Y") chk_Bo.Checked = true;
                if (sArg_dr_1["CHK_CU"].ToString() == "Y") chk_Cu.Checked = true;
                if (sArg_dr_1["CHK_ETA"].ToString() == "Y") chk_ETA.Checked = true;
                if (sArg_dr_1["CHK_DOC"].ToString() == "Y") chk_Doc.Checked = true;
                if (sArg_dr_1["CHK_EM_UP"].ToString() == "Y") chk_EM_Up.Checked = true;
                if (sArg_dr_1["CHK_EM_DOWN"].ToString() == "Y") chk_EM_Down.Checked = true;

                txt_File.Text = sArg_dr_1["DOC_FILE"].ToString().Trim();
                mem_Remark.Text = sArg_dr_1["REMARK"].ToString().Trim();



            }

            if ((txt_Ship_Method.Text == "LCL" || txt_Ship_Method.Text == "AIR") && txt_Ship_Type.Text == "수입")
            {
                //===== LCL 또는 AIR 이면서 수입인 경우

                switch (sArg_dr_1["TRUCKING_METHOD"].ToString().Trim())
                {
                    case "FCL": rad_AI_FCL.Checked = true; rad_AI_LCL.Checked = false; break;
                    case "LCL": rad_AI_FCL.Checked = false; rad_AI_LCL.Checked = true; break;
                    default: rad_AI_FCL.Checked = false; rad_AI_LCL.Checked = true; break;
                }

                dtm_AI_Pick_Req_DT.Text = sArg_dr_1["B_PICK_REQ_DT"].ToString().Trim();
                cbo_AI_ABC_Comp.Text = sArg_dr_1["ABC_COMP"].ToString().Trim();
                txt_AI_Regi_Comp.Text = sArg_dr_1["REGI_COMP"].ToString().Trim();
                txt_AI_Regi_Comp_PIC.Text = sArg_dr_1["REGI_COMP_PIC"].ToString().Trim();
                txt_AI_Regi_Comp_Tel.Text = sArg_dr_1["REGI_COMP_TEL"].ToString().Trim();

                txt_AI_CUST_Name.Text = sArg_dr_1["CUST_NAME"].ToString().Trim();
                txt_AI_CUST_PIC.Text = sArg_dr_1["CUST_PIC"].ToString().Trim();
                txt_AI_CUST_Tel.Text = sArg_dr_1["CUST_TEL"].ToString().Trim();

                txt_AI_POL.Text = sArg_dr_1["POL"].ToString().Trim();
                txt_AI_POD.Text = sArg_dr_1["POD"].ToString().Trim();

                txt_Imp_Booking_No.Text = sArg_dr_1["BOOKING_NO"].ToString().Trim();

                dtm_OUT_Req_DT.Text = sArg_dr_1["OUT_REQ_DT"].ToString().Trim();
                txt_OUT_Req_Time.Text = sArg_dr_1["OUT_REQ_TIME"].ToString().Trim();
                txt_OUT_PIC.Text = sArg_dr_1["OUT_PIC"].ToString().Trim();
                txt_WH_Tel.Text = sArg_dr_1["WH_TEL"].ToString().Trim();
                txt_OUT_WH_Name.Text = sArg_dr_1["WH_ADDR"].ToString().Trim();
                txt_AI_HBL_No.Text = sArg_dr_1["HBL_NO"].ToString().Trim();
                txt_AI_Target_Nation.Text = sArg_dr_1["TARGET_NATION"].ToString().Trim();

                txt_AI_Down_Comp.Text = sArg_dr_1["DOWN_COMP"].ToString().Trim();
                txt_AI_Down_PIC.Text = sArg_dr_1["DOWN_PIC"].ToString().Trim();
                txt_AI_Down_Tel.Text = sArg_dr_1["DOWN_TEL"].ToString().Trim();
                txt_AI_Down_Mobile.Text = sArg_dr_1["DOWN_MOBILE"].ToString().Trim();
                txt_AI_Down_Req_DT.Text = sArg_dr_1["DOWN_REQ_DT"].ToString().Trim();
                txt_AI_Down_Req_Time.Text = sArg_dr_1["DOWN_REQ_TIME"].ToString().Trim();
                txt_AI_Down_Addr.Text = sArg_dr_1["DOWN_ADDR"].ToString().Trim();

                dr_2 = f_om_truck_dim.get_Truck_DIM(txt_Booking_No.Text.Trim());
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        grd_List_View_1.AddNewRow();
                        iRowHandle = grd_List_View_1.GetRowHandle(grd_List_View_1.DataRowCount);

                        grd_List_View_1.SetRowCellValue(iRowHandle, "unit", dr_2["UNIT"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "horizontal", dr_2["HORIZONTAL"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "vertical", dr_2["VERTICAL"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "height", dr_2["HEIGHT"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "qty", dr_2["QTY"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "wt", dr_2["WT"].ToString().Trim());
                        grd_List_View_1.SetRowCellValue(iRowHandle, "size", dr_2["SIZE"].ToString().Trim());
                    }
                }
                dr_2.Close();
                grd_List_View_1.RefreshData();

                //=====
                if (sArg_dr_1["CHK_BO"].ToString() == "Y") chk_AI_Bo.Checked = true;
                if (sArg_dr_1["CHK_CU"].ToString() == "Y") chk_AI_Cu.Checked = true;
                if (sArg_dr_1["CHK_ETA"].ToString() == "Y") chk_AI_ETA.Checked = true;
                if (sArg_dr_1["CHK_DOC"].ToString() == "Y") chk_AI_Doc.Checked = true;
                if (sArg_dr_1["CHK_EM_UP"].ToString() == "Y") chk_AI_EM_Up.Checked = true;
                if (sArg_dr_1["CHK_EM_DOWN"].ToString() == "Y") chk_AI_EM_Down.Checked = true;

                txt_File_1.Text = sArg_dr_1["DOC_FILE"].ToString().Trim();
                mem_AI_Remark.Text = sArg_dr_1["REMARK"].ToString().Trim();

            }

        }

        private void sub_Get_Booking_Data(string sArg_Booking_No, string sArg_Truck_Code)
        {
            //=====
            int iRowHandle, iCNT;
            string sCust_ID, sHBL_No, s_Pickup_Data, sPickup_Date, sPickup_Time, sDown_Place, sHorizontal, sVertical, sHeight, sQty, sWT, sSize, sPKG_Unit;
            string[] aDown_Place;
            char cCHR;

            //=====
            SqlDataReader dr_1 = null;
            SqlDataReader dr_2 = null;

            //=====
            cCHR = '/';

            //=====
            dr_1 = f_om_booking.get_Booking_1(sArg_Booking_No, sArg_Truck_Code);
            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();

                sCust_ID = dr_1["CUST_ID"].ToString().Trim();

                sHBL_No = dr_1["HBL_NO"].ToString().Trim();

                sPKG_Unit = dr_1["PKG_UNIT"].ToString().Trim();
                if (sPKG_Unit == "PLT(S)") sPKG_Unit = "P/T";
                if (sPKG_Unit == "CTN(S)") sPKG_Unit = "C/T";

                //=====
                if (txt_Ship_Type.Text == "수입")
                    tab_Main.SelectedTabPage = tab_2;
                else
                    tab_Main.SelectedTabPage = tab_1;

                //=====
                s_Pickup_Data = dr_1["PICKUP_TM"].ToString().Trim();
                if (s_Pickup_Data != "")
                {

                    sPickup_Date = dr_1["PICKUP_TM"].ToString().Trim().Substring(0, 8);
                    sPickup_Time = dr_1["PICKUP_TM"].ToString().Trim().Substring(8, (s_Pickup_Data.Length - 8));
                }
                else
                {
                    sPickup_Date = "";
                    sPickup_Time = "";
                }

                //=====
                //if (txt_Ship_Method.Text == "FCL")
                //{
                //    //=====
                //    XtraMessageBox.Show("준비되지 않은 Spec. 입니다.  전산팀에 문의 바랍니다...!   ", "[ Error.. FCL Spec. ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    return;
                //}

                if ((txt_Ship_Method.Text == "FCL" || txt_Ship_Method.Text == "LCL" || txt_Ship_Method.Text == "AIR") && txt_Ship_Type.Text == "수출")
                {
                    //===== LCL 또는 AIR 수출인 경우
                    txt_HBL_No.Text = sHBL_No; // HOUSE Number GET 추가 2017 06 09

                    dtm_Pick_Req_DT.Text = Common.comVarUserDate;
                    cbo_ABC_Comp.Text = "서울본사";
                    txt_Regi_Comp.Text = "포맨해운항공";
                    txt_Regi_Comp_PIC.Text = Common.comVarUser_K_Name + Common.comVarUserPosition;
                    txt_Regi_Comp_Tel.Text = Common.comVarUser_TEL;

                    txt_CUST_Name.Text = dr_1["CUST_NAME"].ToString().Trim();
                    txt_CUST_PIC.Text = dr_1["CUST_PIC_NAME"].ToString().Trim();
                    txt_CUST_Tel.Text = dr_1["CUST_TEL"].ToString().Trim();

                    txt_POL.Text = dr_1["POL_NAME"].ToString().Trim();

                    if (dr_1["DELIVERY_PORT_NAME"].ToString().Trim() != "")
                        txt_POD.Text = dr_1["DELIVERY_PORT_NAME"].ToString().Trim();
                    else
                        txt_POD.Text = dr_1["POD_NAME"].ToString().Trim();

                    dtm_Pick_Req_DT.Text = sPickup_Date;
                    
                    //=====
                    txt_Pick_Comp.Text = dr_1["CUST_NAME"].ToString().Trim();
                    if (dr_1["UP_PLACE"].ToString().Trim() != "")
                        txt_Pick_Comp.Text = dr_1["UP_PLACE"].ToString().Trim();

                    if (txt_Ship_Method.Text == "AIR" && txt_Ship_Type.Text == "수출")
                    {
                        if (sCust_ID == "WLAX01")                            //===== 강제로 입력 AIR팀 기민정대리 요청
                            txt_Pick_Comp.Text = "주식회사 유한팩";
                    }

                    //=====
                    txt_Pick_Comp_PIC.Text = dr_1["PICKUP_PIC"].ToString().Trim();
                    txt_Pick_Comp_Tel.Text = dr_1["PICKUP_TEL"].ToString().Trim();
                    txt_Pick_Comp_Mobile.Text = dr_1["PICKUP_MOBILE"].ToString().Trim();
                    txt_Pick_Comp_Time.Text = sPickup_Time;

                    if (dr_1["PICKUP_PLACE"].ToString().Trim() != "")
                    {
                        txt_Pick_Comp_Addr.Text = dr_1["PICKUP_PLACE"].ToString().Trim();
                    }
                    else
                    {
                        iCNT = 0;
                        dr_2 = f_co_cust_3.get_CUST3_DR(sCust_ID);
                        if (dr_2.HasRows)
                        {
                            while (dr_2.Read())
                            {
                                //=====
                                txt_Pick_Comp_Addr.Text = dr_2["PICKUP_PLACE"].ToString().Trim();

                                cbo_Pick_Addr_List.Properties.Items.Add(txt_Pick_Comp_Addr.Text + "          ");

                                iCNT++;

                                if (iCNT == 2)
                                {
                                    XtraMessageBox.Show("픽업지 주소 정보가 여러개 존재합니다.  확인 바랍니다...!", "[ 픽업지 정보 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                }
                            }
                            cbo_Pick_Addr_List.Properties.Items.Add("          ");
                        }
                        dr_2.Close();
                    }

                    txt_Down_Req_DT.Text = "";
                    txt_Down_Req_Time.Text = "";

                    if (dr_1["DELIVERY_PORT_NAME"].ToString().Trim() != "")
                        txt_Target_Nation.Text = dr_1["DELIVERY_PORT_NAME"].ToString().Trim();
                    else
                        txt_Target_Nation.Text = dr_1["POD_NAME"].ToString().Trim();

                    if ((txt_Ship_Method.Text == "FCL" || txt_Ship_Method.Text == "LCL") && txt_Ship_Type.Text == "수출")
                    {
                        //=====
                        txt_CFS_PIC.Enabled = true; txt_CFS_PIC.BackColor = Color.White;
                        txt_CFS_Tel.Enabled = true; txt_CFS_Tel.BackColor = Color.White;
                        txt_Vess_Voya.Enabled = true; txt_Vess_Voya.BackColor = Color.White;
                        txt_ETD.Enabled = true; txt_ETD.BackColor = Color.White;
                        txt_CFS_Name.Enabled = true; txt_CFS_Name.BackColor = Color.White;
                        txt_CFS_Addr.Enabled = true; txt_CFS_Addr.BackColor = Color.White;

                        txt_CFS_PIC.Text = dr_1["BRING_PIC"].ToString().Trim();
                        txt_CFS_Tel.Text = dr_1["BRING_TEL"].ToString().Trim();
                        txt_Vess_Voya.Text = dr_1["VESSEL"].ToString().Trim() + "/" + dr_1["VOYAGE"].ToString().Trim();

                        if (dr_1["PORT_1_ETD"].ToString().Trim() != "")
                            txt_ETD.Text = Common.convert_8_DateTime(dr_1["PORT_1_ETD"].ToString().Trim());

                        sDown_Place = dr_1["DOWN_PLACE"].ToString().Trim();
                        if (sDown_Place != "")
                        {
                            aDown_Place = sDown_Place.Split(cCHR);
                            txt_CFS_Name.Text = aDown_Place[1].Trim();
                        }

                        txt_CFS_Addr.Text = dr_1["BRING_PLACE"].ToString().Trim();

                        //=====
                        txt_Exp_Booking_No.Text = dr_1["BOOKING_NO"].ToString().Trim();

                        //=====
                        txt_AIRPort_PIC.Enabled = false; txt_AIRPort_PIC.BackColor = Color.FromArgb(224, 224, 224);
                        txt_AIRPort_Tel.Enabled = false; txt_AIRPort_Tel.BackColor = Color.FromArgb(224, 224, 224);
                        txt_AIRPort_ETD.Enabled = false; txt_AIRPort_ETD.BackColor = Color.FromArgb(224, 224, 224);
                        txt_AIRPort_Down_Addr.Enabled = false; txt_AIRPort_Down_Addr.BackColor = Color.FromArgb(224, 224, 224);
                    }

                    if (txt_Ship_Method.Text == "AIR" && txt_Ship_Type.Text == "수출")
                    {
                        //=====
                        txt_AIRPort_PIC.Enabled = true; txt_AIRPort_PIC.BackColor = Color.White;
                        txt_AIRPort_Tel.Enabled = true; txt_AIRPort_Tel.BackColor = Color.White;
                        txt_AIRPort_Down_Addr.Enabled = true; txt_AIRPort_Down_Addr.BackColor = Color.White;

                        //sCust_ID_1 = dr_1["DOWN_CODE"].ToString().Trim();
                        //iCNT = 0;
                        //dr_2 = f_co_cust_3.get_CUST3_DR(sCust_ID_1);
                        //if (dr_2.HasRows)
                        //{
                        //    while (dr_2.Read())
                        //    {
                        //        //=====
                        //        txt_AIRPort_PIC.Text = dr_2["PIC_NAME"].ToString().Trim();
                        //        txt_AIRPort_Tel.Text = dr_2["PIC_TEL"].ToString().Trim();
                        //        txt_AIRPort_Down_Addr.Text = dr_2["PICKUP_PLACE"].ToString().Trim();

                        //        cbo_Down_Addr_List.Properties.Items.Add(txt_AIRPort_Down_Addr.Text + "          ");

                        //        iCNT++;

                        //        if (iCNT == 2)
                        //        {
                        //            XtraMessageBox.Show("공항 하차지 정보가 여러개 존재합니다.  확인 바랍니다...!", "[ 하차지 정보 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        //        }
                        //    }
                        //    cbo_Down_Addr_List.Properties.Items.Add("          ");
                        //}
                        //dr_2.Close();

                        txt_AIRPort_PIC.Text = dr_1["BRING_PIC"].ToString().Trim();
                        txt_AIRPort_Tel.Text = dr_1["BRING_TEL"].ToString().Trim();
                        txt_AIRPort_Down_Addr.Text = dr_1["BRING_PLACE"].ToString().Trim();

                        //=====
                        txt_CFS_PIC.Enabled = false; txt_CFS_PIC.BackColor = Color.FromArgb(224, 224, 224);
                        txt_CFS_Tel.Enabled = false; txt_CFS_Tel.BackColor = Color.FromArgb(224, 224, 224);
                        txt_Vess_Voya.Enabled = false; txt_Vess_Voya.BackColor = Color.FromArgb(224, 224, 224);
                        txt_ETD.Enabled = false; txt_ETD.BackColor = Color.FromArgb(224, 224, 224);
                        txt_CFS_Name.Enabled = false; txt_CFS_Name.BackColor = Color.FromArgb(224, 224, 224);
                        txt_CFS_Addr.Enabled = false; txt_CFS_Addr.BackColor = Color.FromArgb(224, 224, 224);

                        txt_AIRPort_ETD.Enabled = false; txt_AIRPort_ETD.BackColor = Color.FromArgb(224, 224, 224);
                    }

                    //===== Dimension
                    dr_2 = f_om_booking_dimension.get_Dimension(txt_Booking_No.Text);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //=====
                            sHorizontal = dr_2["HORIZONTAL"].ToString().Trim();
                            sVertical = dr_2["VERTICAL"].ToString().Trim();
                            sHeight = dr_2["HIGH"].ToString().Trim();
                            sQty = dr_2["QTY"].ToString().Trim();
                            sWT = dr_2["GWT"].ToString().Trim();
                            sSize = "0";

                            grd_List_View.AddNewRow();
                            iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                            grd_List_View.SetRowCellValue(iRowHandle, "unit", sPKG_Unit);
                            grd_List_View.SetRowCellValue(iRowHandle, "horizontal", sHorizontal);
                            grd_List_View.SetRowCellValue(iRowHandle, "vertical", sVertical);
                            grd_List_View.SetRowCellValue(iRowHandle, "height", sHeight);
                            grd_List_View.SetRowCellValue(iRowHandle, "qty", sQty);
                            grd_List_View.SetRowCellValue(iRowHandle, "wt", sWT);
                            grd_List_View.SetRowCellValue(iRowHandle, "size", sSize);
                        }
                    }
                    dr_2.Close();

                    grd_List_View.RefreshData();
                    grd_List_View.FocusedRowHandle = 0;
                }

                if ((txt_Ship_Method.Text == "LCL" || txt_Ship_Method.Text == "AIR") && txt_Ship_Type.Text == "수입")
                {
                    //===== LCL 또는 AIR 이면서 수입인 경우
                    dtm_AI_Pick_Req_DT.Text = "";
                    cbo_AI_ABC_Comp.Text = "서울본사";
                    txt_AI_Regi_Comp.Text = "포맨해운항공";
                    txt_AI_Regi_Comp_PIC.Text = Common.comVarUser_K_Name + Common.comVarUserPosition;
                    txt_AI_Regi_Comp_Tel.Text = Common.comVarUser_TEL;

                    txt_AI_CUST_Name.Text = dr_1["CUST_NAME"].ToString().Trim();
                    txt_AI_CUST_PIC.Text = dr_1["CUST_PIC_NAME"].ToString().Trim();
                    txt_AI_CUST_Tel.Text = dr_1["CUST_TEL"].ToString().Trim();

                    txt_AI_POL.Text = dr_1["POL_NAME"].ToString().Trim();

                    if (dr_1["DELIVERY_PORT_NAME"].ToString().Trim() != "")
                        txt_AI_POD.Text = dr_1["DELIVERY_PORT_NAME"].ToString().Trim();
                    else
                        txt_AI_POD.Text = dr_1["POD_NAME"].ToString().Trim();

                    //===== 픽업정보가 아니라 도착일 정보임
                    //dtm_OUT_Req_DT.Text = sPickup_Date;
                    //txt_OUT_Req_Time.Text = sPickup_Time;

                    //=====
                    txt_Imp_Booking_No.Text = dr_1["BOOKING_NO"].ToString().Trim();

                    txt_OUT_PIC.Text = dr_1["PICKUP_PIC"].ToString().Trim();
                    txt_WH_Tel.Text = dr_1["PICKUP_TEL"].ToString().Trim();
                    txt_OUT_WH_Name.Text = dr_1["PICKUP_PLACE"].ToString().Trim();
                    txt_AI_HBL_No.Text = "";

                    if (dr_1["DELIVERY_PORT_NAME"].ToString().Trim() != "")
                        txt_AI_Target_Nation.Text = dr_1["DELIVERY_PORT_NAME"].ToString().Trim();
                    else
                        txt_AI_Target_Nation.Text = dr_1["POD_NAME"].ToString().Trim();

                    txt_AI_Down_Comp.Text = "";
                    txt_AI_Down_PIC.Text = dr_1["BRING_PIC"].ToString().Trim();
                    txt_AI_Down_Tel.Text = dr_1["BRING_TEL"].ToString().Trim();
                    txt_AI_Down_Mobile.Text = dr_1["BRING_MOBILE"].ToString().Trim();

                    //===== 하차 요청 시간
                    txt_AI_Down_Req_DT.Text = sPickup_Date;
                    txt_AI_Down_Req_Time.Text = sPickup_Time;
                   
                    txt_AI_Down_Addr.Text = dr_1["BRING_PLACE"].ToString().Trim();

                    txt_AI_HBL_No.Text = sHBL_No;

                    //===== Dimension
                    dr_2 = f_om_booking_dimension.get_Dimension(txt_Booking_No.Text);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //=====
                            sHorizontal = dr_2["HORIZONTAL"].ToString().Trim();
                            sVertical = dr_2["VERTICAL"].ToString().Trim();
                            sHeight = dr_2["HIGH"].ToString().Trim();
                            sQty = dr_2["QTY"].ToString().Trim();
                            sWT = dr_2["VWT"].ToString().Trim();
                            sSize = "0";

                            grd_List_View_1.AddNewRow();
                            iRowHandle = grd_List_View_1.GetRowHandle(grd_List_View_1.DataRowCount);

                            grd_List_View_1.SetRowCellValue(iRowHandle, "unit", sPKG_Unit);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "horizontal", sHorizontal);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "vertical", sVertical);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "height", sHeight);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "qty", sQty);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "wt", sWT);
                            grd_List_View_1.SetRowCellValue(iRowHandle, "size", sSize);
                        }
                    }
                    dr_2.Close();

                    grd_List_View_1.RefreshData();
                    grd_List_View_1.FocusedRowHandle = 0;
                }

            }
            dr_1.Close();

        }

        private void FormClear()
        {
            //=====
            txt_ABC_Order_No.Text = "";
            txt_Status.Text = "";

            //===== LCL 및 AIR 수출인 경우
            dtm_Pick_Req_DT.Text = "";
            cbo_ABC_Comp.Text = "";
            txt_Regi_Comp.Text = "";
            txt_Regi_Comp_PIC.Text = "";
            txt_Regi_Comp_Tel.Text = "";

            txt_CUST_Name.Text = "";
            txt_CUST_PIC.Text = "";
            txt_CUST_Tel.Text = "";

            txt_POL.Text = "";
            txt_POD.Text = "";

            txt_Pick_Comp.Text = "";
            txt_Pick_Comp_PIC.Text = "";
            txt_Pick_Comp_Tel.Text = "";
            txt_Pick_Comp_Mobile.Text = "";
            txt_Pick_Comp_Time.Text = "";
            txt_Pick_Comp_Addr.Text = "";

            txt_Down_Req_DT.Text = "";
            txt_Down_Req_Time.Text = "";
            txt_Target_Nation.Text = "";
            txt_HBL_No.Text = "";

            txt_Exp_Booking_No.Text = "";

            txt_CFS_PIC.Text = "";
            txt_CFS_Tel.Text = "";
            txt_Vess_Voya.Text = "";
            txt_ETD.Text = "";
            txt_CFS_Name.Text = "";
            txt_CFS_Addr.Text = "";

            txt_AIRPort_PIC.Text = "";
            txt_AIRPort_Tel.Text = "";
            txt_AIRPort_Down_Addr.Text = "";

            cbo_Pick_Addr_List.Properties.Items.Clear();
            cbo_Down_Addr_List.Properties.Items.Clear();

            chk_Bo.Checked = false;
            chk_Cu.Checked = false;
            chk_ETA.Checked = false;
            chk_Doc.Checked = false;
            chk_EM_Up.Checked = false;
            chk_EM_Down.Checked = false;

            txt_File.Text = "";
            mem_Remark.Text = "";

            //===== AIR 수입인 경우
            dtm_AI_Pick_Req_DT.Text = "";
            cbo_AI_ABC_Comp.Text = "";
            txt_AI_Regi_Comp.Text = "";
            txt_AI_Regi_Comp_PIC.Text = "";
            txt_AI_Regi_Comp_Tel.Text = "";

            txt_AI_CUST_Name.Text = "";
            txt_AI_CUST_PIC.Text = "";
            txt_AI_CUST_Tel.Text = "";

            txt_Imp_Booking_No.Text = "";

            dtm_OUT_Req_DT.Text = "";
            txt_OUT_Req_Time.Text = "";
            txt_OUT_PIC.Text = "";
            txt_WH_Tel.Text = "";
            txt_OUT_WH_Name.Text = "";
            txt_AI_HBL_No.Text = "";
            txt_AI_Target_Nation.Text = "";

            txt_AI_Down_Comp.Text = "";
            txt_AI_Down_PIC.Text = "";
            txt_AI_Down_Tel.Text = "";
            txt_AI_Down_Mobile.Text = "";
            txt_AI_Down_Req_Time.Text = "";
            txt_AI_Down_Addr.Text = "";

            chk_AI_Bo.Checked = false;
            chk_AI_Cu.Checked = false;
            chk_AI_ETA.Checked = false;
            chk_AI_Doc.Checked = false;
            chk_AI_EM_Up.Checked = false;
            chk_AI_EM_Down.Checked = false;

            txt_File_1.Text = "";
            mem_AI_Remark.Text = "";

            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;

            _tbl_1.Clear();
            grd_List_1.DataSource = null;
            grd_List_1.DataSource = _tbl_1;

            rad_FCL.Checked = false;
            rad_LCL.Checked = true;
            rad_AI_FCL.Checked = false;
            rad_AI_LCL.Checked = true;


            //=====
            Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Insert_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.AddNewRow();
            int iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
            grd_List_View.SetRowCellValue(iRowHandle, "unit", "P/T");
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.DeleteRow(grd_List_View.FocusedRowHandle);
        }

        private void cmd_Insert_1_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.AddNewRow();
            int iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
            grd_List_View.SetRowCellValue(iRowHandle, "unit", "C/T");
        }

        private void cmd_Delete_1_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_1.DeleteRow(grd_List_View_1.FocusedRowHandle);
        }

        private void cmd_Find_File_Click(object sender, EventArgs e)
        {
            //=====
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ 추가 서류 ]";

            if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                txt_File.Text = _fileDialog.FileName;
            }

            //=====
            if (txt_File.Text != "")
                chk_Doc.Checked = true;
            else
                chk_Doc.Checked = false;

        }

        private void cmd_Find_File_1_Click(object sender, EventArgs e)
        {
            //=====
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ 추가 서류 ]";

            if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                txt_File_1.Text = _fileDialog.FileName;
            }

            //=====
            if (txt_File_1.Text != "")
                chk_AI_Doc.Checked = true;
            else
                chk_AI_Doc.Checked = false;

        }

        private void cmd_EDI_Send_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sDim_Unit_Check, sEDI_Send_File_Name, sCurr_Path, sMove_Path, sSourceFile, sDestFile, sCurr_Date, sPickup_Date;
            string sResult, sOrder_Date_S, sCancel_Date;
            string sSeq, sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize, sTruck_Code;
            string sShip_Method;
            string sBackup_Path = "", sBackupFile = "";

            //=====
            if (cbo_Truck_Code.Text == "ABC로지스")
                sTruck_Code = "ABC008";
            else if (cbo_Truck_Code.Text == "원더로지스")
                sTruck_Code = "WON189";
            else
                sTruck_Code = "";

            //=====
            SqlDataReader dr_1;

            //===== 수출 하차 요청 시간 체크
            if (txt_Ship_Type.Text.Trim() == "수출")
            {
                if (txt_Down_Req_Time.Text.Trim().Length != 4) { XtraMessageBox.Show("하차 요청 시간을 정확히 입력 해주세요...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); txt_Down_Req_Time.Focus(); return; }
            }
            else
            {
                //===== 수입 하차 요청 시간 체크
                if (txt_AI_Down_Req_Time.Text.Trim().Length != 4) { XtraMessageBox.Show("하차 요청 시간을 정확히 입력 해주세요...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error); txt_AI_Down_Req_Time.Focus(); return; }
            }

            //=====
            if ((txt_Status.Text.Trim() == "오더등록" || txt_Status.Text.Trim() == "오더등록완료" || txt_Status.Text.Trim() == "상차준비예정" || txt_Status.Text.Trim() == "상차완료" ||
                 txt_Status.Text.Trim() == "하차준비예정" || txt_Status.Text.Trim() == "하차완료" || txt_Status.Text.Trim() == "오더취소") && rad_Order_Regi.Checked == true)
            {
                if (txt_Status.Text.Trim() == "오더취소" && rad_Order_Regi.Checked == true)
                {
                    XtraMessageBox.Show("오더취소 완료 후 재전송이 가능 합니다...!   ", "[ Error.. Re-Send ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    DialogResult sCancelYesNo = XtraMessageBox.Show("재전송은 안됩니다.  재전송 필요시 Web 에서 수정하세요...!   " + "\n" +
                                                                    "그러나 첨부서류 전송은 가능 합니다.   첨부서류 전송을 하시겠습니까 ...?   ", "[ EDI Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sCancelYesNo.ToString() == "Cancel")
                        return;

                    //=====
                    sResult = edi_Attatch_DOC_Send(txt_Ship_Type.Text);

                    if (sResult == "첨부서류 전송 OK")
                    {
                        XtraMessageBox.Show("첨부서류 전송 완료...!   ", "[ EDI Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        XtraMessageBox.Show("첨부서류 전송 실패...!   ", "[ EDI Send ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                return;
            }

            //if ((txt_Status.Text.Trim() == "오더등록" || txt_Status.Text.Trim() == "오더등록완료" || txt_Status.Text.Trim() == "상차준비예정" || txt_Status.Text.Trim() == "상차완료" ||
            //     txt_Status.Text.Trim() == "하차준비예정" || txt_Status.Text.Trim() == "하차완료" || txt_Status.Text.Trim() == "오더취소" || txt_ABC_Order_No.Text == "") 
            //     && rad_Order_Cancel.Checked == true)
            //{
            //    XtraMessageBox.Show("오더취소 불가 합니다.  오더취소 완료 이후 사용이 가능 합니다...!   ", "[ Error.. Order-Cancel ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    return;
            //}

            if (rad_Order_Cancel.Checked == true)
            {

                if (txt_ABC_Order_No.Text == "")
                {
                    XtraMessageBox.Show("오더등록완료 이후 부터 오더 취소가 가능합니다...!   ", "[ Error.. Cancel ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                //=====
                DialogResult sCancelYesNo = XtraMessageBox.Show("Would you like to Truck Order Cancel EDI Send it...? ", "[ EDI Cancel Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sCancelYesNo.ToString() == "Cancel")
                    return;

                //===== 오더취소 로직 XML
                sResult = cancel_Order_No(txt_Booking_No.Text.Trim());

                if (sResult == "Cancel OK")
                {
                    //=====
                    sCancel_Date = Common.GetSystemDate_1();

                    //===== Cacel BD 저장
                    sResult = f_om_truck_edi.update_Truck_EDI_Cancel(txt_Booking_No.Text.Trim(), sCancel_Date);

                    sResult = f_om_truck_edi_cancel.save_Truck_EDI_Cancel(txt_Booking_No.Text.Trim(), sCancel_Date, sTruck_Code);

                    //===== ABC 로직스 업체 EDI Booking 시행시 OMS Booking Job Process 부분 UpDate
                    if (cbo_Truck_Code.Text == "ABC로지스")
                        sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "ABC 로직스", "N");
                    else if (cbo_Truck_Code.Text == "원더로지스")
                        sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "원더 로지스", "N");
                    else
                        sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "기타 운송사", "N");
                    
                    //===== Dash-Board Job Work 부분 Update
                    sResult = f_om_job_work.update_Job_Work_Pickup(txt_Booking_No.Text.Trim(), "");

                    //=====
                    cmd_Search_Click(null, null);

                    //=====
                    XtraMessageBox.Show("EDI Data(Order Cancel) Send OK...!   ", "[ EDI (Order Cancel) Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                return;
            }

            //=====
            //if (txt_Ship_Method.Text == "FCL" && cbo_Truck_Code.Text == "ABC로지스")
            //{
            //    //=====
            //    XtraMessageBox.Show("ABC로지스는 FCL 전송이 안됩니다...!   ", "[ Error.. FCL Spec. ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    return;
            //}

            if(txt_Ship_Type.Text == "수출")
            {
                //=====
                if (dtm_Pick_Req_DT.Text.Replace("-", "").Replace("_", "") == "" || cbo_ABC_Comp.Text == "" || txt_Regi_Comp.Text == "" || txt_CUST_Name.Text == "" ||
                    txt_Pick_Comp.Text == "" || txt_Down_Req_DT.Text.Replace("-", "").Replace("_", "") == "" || txt_Down_Req_Time.Text == "")
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Pick_Req_DT.Focus();
                    return;
                }

                sDim_Unit_Check = check_DIM_Unit(grd_List_View);
                if (sDim_Unit_Check == "")
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다 (화물제원 품목 정보)...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Pick_Req_DT.Focus();
                    return;
                }

                //===== 픽업 Date 현재 날짜와 비교
                sCurr_Date = DateTime.Now.ToString().Replace("-", "").Substring(0, 8);
                sPickup_Date = dtm_Pick_Req_DT.Text.Replace("-", "");

                if (int.Parse(sCurr_Date) > int.Parse(sPickup_Date))
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다 (Pickup Date 가 현재 날짜 이전 입니다.)...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Pick_Req_DT.Focus();
                    return;
                }
            }
            else
            {
                if (dtm_AI_Pick_Req_DT.Text.Replace("-", "").Replace("_", "") == "" || cbo_AI_ABC_Comp.Text == "" || txt_AI_Regi_Comp.Text == "" || txt_AI_CUST_Name.Text == "" ||
                    txt_AI_Down_Req_Time.Text == "")
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_AI_Pick_Req_DT.Focus();
                    return;
                }

                sDim_Unit_Check = check_DIM_Unit(grd_List_View_1);
                if (sDim_Unit_Check == "")
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다 (화물제원 품목 정보)...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Pick_Req_DT.Focus();
                    return;
                }

                //===== 픽업 Date 현재 날짜와 비교
                sCurr_Date = DateTime.Now.ToString().Replace("-", "").Substring(0, 8);
                sPickup_Date = dtm_AI_Pick_Req_DT.Text.Replace("-", "");

                if (int.Parse(sCurr_Date) > int.Parse(sPickup_Date))
                {
                    XtraMessageBox.Show("Truck EDI 전송 Data 가 충분하지 않습니다 (Pickup Date 가 현재 날짜 이전 입니다.)...!   ", "[ EDI Send Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_AI_Pick_Req_DT.Focus();
                    return;
                }
            }

            //===== New Save
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to Truck EDI Send it...?" + "\n" + "OMS Booking -> Job Process Auto Setting...", "[ EDI Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sOrder_Date_S = Common.GetSystemDate_1();

            //=====
            sResult = f_om_truck_edi.delete_Truck_EDI(txt_Booking_No.Text.Trim());
            sResult = f_om_truck_edi.save_Truck_EDI(this, sOrder_Date_S, sTruck_Code);
            
            //===== EDI Send Date => OMS 픽업 오더 발송 항목에 날짜 저장 [2019.08.28 김철희]
            sResult = f_om_booking.update_Truck_Order_EDI_Date(txt_Booking_No.Text.Trim(), sOrder_Date_S);

            //===== Truck Tracing DAta 기본 자료 생성[2019.08.28 김철희]
            if (txt_Ship_Method.Text == "AIR")
                sShip_Method = "A";
            else if (txt_Ship_Method.Text == "FCL")
                sShip_Method = "F";
            else
                sShip_Method = "L";
            sResult = f_web_truck_trans_info.save_Truck_EDI_Trans(txt_Booking_No.Text.Trim(), sShip_Method);

            sResult = f_om_truck_dim.delete_Truck_DIM(txt_Booking_No.Text.Trim());
            if (txt_Ship_Type.Text == "수출")
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sSeq = (i + 1).ToString("00");

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    sResult = f_om_truck_dim.save_Truck_DIM(txt_Booking_No.Text.Trim(), sSeq, sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize, sTruck_Code);
                }
            }
            else
            {
                //=====
                for (int i = 0; i <= grd_List_View_1.DataRowCount - 1; i++)
                {
                    iRowHandle = grd_List_View_1.GetRowHandle(i);

                    sSeq = (i + 1).ToString("00");

                    sUnit = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["unit"]).ToString();
                    sHori = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["vertical"]).ToString();
                    sheight = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["height"]).ToString();
                    sQTY = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["qty"]).ToString();
                    sWT = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["wt"]).ToString();
                    sSize = grd_List_View_1.GetRowCellValue(iRowHandle, grd_List_View_1.Columns["size"]).ToString();

                    sResult = f_om_truck_dim.save_Truck_DIM(txt_Booking_No.Text.Trim(), sSeq, sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize, sTruck_Code);
                }

            }

            //===== Truck EDI Spec. 생성
            if (cbo_Truck_Code.Text == "ABC로지스")
            {
                sMove_Path = @"\\203.242.219.180\ABC_Truck_EDI\Send";
                sBackup_Path = @"\\203.242.219.180\ABC_Truck_EDI\Send\Backup";
            }
            else if (cbo_Truck_Code.Text == "원더로지스")
            {
                sMove_Path = @"\\203.242.219.180\WONDER_Truck_EDI\Send";
                sBackup_Path = @"\\203.242.219.180\WONDER_Truck_EDI\Send\Backup";
            }
            else
            {
                sMove_Path = "";
                sBackup_Path = "";
            }

            //===== EDI 문서 생성
            sEDI_Send_File_Name = createXML_File(sOrder_Date_S);

            //===== FTP Server 로 전송
            if (sEDI_Send_File_Name != "")
            {
                //=====
                sCurr_Path = Application.StartupPath.ToString();

                sSourceFile = Path.Combine(sCurr_Path, sEDI_Send_File_Name);
                sDestFile = Path.Combine(sMove_Path, sEDI_Send_File_Name);
                sBackupFile = Path.Combine(sBackup_Path, sEDI_Send_File_Name);

                File.Move(sSourceFile, sDestFile);

                //===== Backup 폴더로 복사 [2021.07.20 김철희]
                File.Copy(sDestFile, sBackupFile);
            }

            //===== 첨부서류 전송
            sResult = edi_Attatch_DOC_Send(txt_Ship_Type.Text);

            //sMove_Path = @"\\203.242.219.180\ABC_Truck_EDI\Document";
            //sFileExtension = "";

            //if (txt_Ship_Type.Text == "수출")
            //{
            //    if (chk_Doc.Checked == true && txt_File.Text.Trim() != "")
            //    {
            //        sSourceFile = txt_File.Text.Trim();

            //        sFileExtension = Path.GetExtension(sSourceFile);
            //        sDestFile = Path.Combine(sMove_Path, txt_Booking_No.Text.Trim() + sFileExtension);

            //        File.Copy(sSourceFile, sDestFile);
            //    }
            //}
            //else
            //{
            //    if (chk_AI_Doc.Checked == true && txt_File_1.Text.Trim() != "")
            //    {
            //        sSourceFile = txt_File_1.Text.Trim();

            //        sFileExtension = Path.GetExtension(sSourceFile);
            //        sDestFile = Path.Combine(sMove_Path, txt_Booking_No.Text.Trim() + sFileExtension);

            //        File.Copy(sSourceFile, sDestFile);
            //    }
            //}

            //===== ABC 로직스 업체 EDI Booking 시행시 OMS Booking Job Process 부분 UpDate

            if (cbo_Truck_Code.Text == "ABC로지스")
                sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "ABC 로직스", "Y");
            else if (cbo_Truck_Code.Text == "원더로지스")
                sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "원더 로지스", "Y");
            else
                sResult = f_om_job_check.update_Job_Check_Truck_ACT(txt_Booking_No.Text.Trim(), "기타 운송사", "Y");

            //===== Dash-Board Job Work 부분 Update
            dr_1 = f_om_job_work.get_Job_Work(txt_Booking_No.Text.Trim());
            if (dr_1.HasRows)
            {
                //===== Update
                sResult = f_om_job_work.update_Job_Work_Pickup(txt_Booking_No.Text.Trim(), "Y");
            }
            else
            {
                //===== Insert
                sResult = f_om_job_work.save_Job_Work_Pickup(txt_Booking_No.Text.Trim(), "Y");
            }
            dr_1.Close();

            //=====
            cmd_Search_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

            //=====
            XtraMessageBox.Show("EDI Data Send OK...!   ", "[ EDI Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

        }

        private string edi_Attatch_DOC_Send(string sArg_Ship_Type)
        {
            //=====
            string sMove_Path, sFileExtension, sSourceFile, sDestFile, sReturn_STR = "";

            if (cbo_Truck_Code.Text == "ABC로지스")
                sMove_Path = @"\\203.242.219.180\ABC_Truck_EDI\Document";
            else if (cbo_Truck_Code.Text == "원더로지스")
                sMove_Path = @"\\203.242.219.180\WONDER_Truck_EDI\Document";
            else
                sMove_Path = "";
           
            sFileExtension = "";

            if (sArg_Ship_Type == "수출")
            {
                if (chk_Doc.Checked == true && txt_File.Text.Trim() != "")
                {
                    sSourceFile = txt_File.Text.Trim();

                    if (File.Exists(sSourceFile))
                    {
                        sFileExtension = Path.GetExtension(sSourceFile);
                        sDestFile = Path.Combine(sMove_Path, txt_Booking_No.Text.Trim() + sFileExtension);

                        File.Copy(sSourceFile, sDestFile);

                        sReturn_STR = "첨부서류 전송 OK";

                        //=====
                        f_om_truck_edi.update_Truck_EDI_Attatch_DOC(txt_Booking_No.Text.Trim(), sSourceFile);
                    }
                }
            }
            else
            {
                if (chk_AI_Doc.Checked == true && txt_File_1.Text.Trim() != "")
                {
                    sSourceFile = txt_File_1.Text.Trim();

                    if (File.Exists(sSourceFile))
                    {
                        sFileExtension = Path.GetExtension(sSourceFile);
                        sDestFile = Path.Combine(sMove_Path, txt_Booking_No.Text.Trim() + sFileExtension);

                        File.Copy(sSourceFile, sDestFile);

                        sReturn_STR = "첨부서류 전송 OK";

                        //=====
                        f_om_truck_edi.update_Truck_EDI_Attatch_DOC(txt_Booking_No.Text.Trim(), sSourceFile);
                    }
                }
            }

            //=====
            return sReturn_STR;
        }

        private string cancel_Order_No(string sArg_Booking_No)
        {
            //=====
            string sMove_Path, sEDI_Send_File_Name, sCurr_Path, sSourceFile, sDestFile;

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("cancelWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");
            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";

            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";      
             
            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();

            //=====
            _createWorkOrder.AppendChild(workOrderNumber);
            _createWorkOrder.AppendChild(originatorCode);
            _createWorkOrder.AppendChild(receiverCode);
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sEDI_Send_File_Name = "CancelWorkOrder_" + sArg_Booking_No + ".xml";

            using (TextWriter sw = new StreamWriter(sEDI_Send_File_Name, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //===== Truck EDI Spec. 생성
            if (cbo_Truck_Code.Text == "ABC로지스")
                sMove_Path = @"\\203.242.219.180\ABC_Truck_EDI\Send";
            else if (cbo_Truck_Code.Text == "원더로지스")
                sMove_Path = @"\\203.242.219.180\WONDER_Truck_EDI\Send";
            else
                sMove_Path = "";          

            //===== FTP Server 로 전송
            if (sEDI_Send_File_Name != "")
            {
                //=====
                sCurr_Path = Application.StartupPath.ToString();

                sSourceFile = Path.Combine(sCurr_Path, sEDI_Send_File_Name);
                sDestFile = Path.Combine(sMove_Path, sEDI_Send_File_Name);

                File.Move(sSourceFile, sDestFile);
            }

            //=====
            return "Cancel OK";
        }

        private string check_DIM_Unit(object sender)
        {
            //=====
            int iRowHandle;
            string sReturn_Result = "KWD";

            //=====
            GridView _view = sender as GridView;

            for (int i = 0; i < _view.RowCount; i++ )
            {
                iRowHandle = _view.GetRowHandle(i);
                sReturn_Result = _view.GetRowCellValue(iRowHandle, _view.Columns[0]).ToString().Trim();
                if (sReturn_Result == "")
                {
                    break;
                }
            }

            //=====
            return sReturn_Result;
        }

        private string createXML_File(string sOrder_Date)
        {
            //=====
            string sReturn_Result = "";

            //===== Shipment 에 따라 변수 조정
            //if (txt_Ship_Method.Text == "FCL" && txt_Ship_Type.Text == "수출")
            //    XtraMessageBox.Show("FCL 수출 EDI Spec. 준비되지 않았습니다.  전산팀에 문의 바랍니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //if (txt_Ship_Method.Text == "FCL" && txt_Ship_Type.Text == "수입")
            //    XtraMessageBox.Show("FCL 수입 EDI Spec. 준비되지 않았습니다.  전산팀에 문의 바랍니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            if (txt_Ship_Method.Text == "FCL" && txt_Ship_Type.Text == "수출")
                sReturn_Result = createXML_SEA_Outbound_FCL(sOrder_Date);

            if (txt_Ship_Method.Text == "FCL" && txt_Ship_Type.Text == "수입")
                sReturn_Result = createXML_SEA_Inbound_FCL(sOrder_Date);

            if (txt_Ship_Method.Text == "LCL" && txt_Ship_Type.Text == "수출")
                sReturn_Result = createXML_SEA_Outbound(sOrder_Date);

            if (txt_Ship_Method.Text == "LCL" && txt_Ship_Type.Text == "수입")
                sReturn_Result = createXML_SEA_Inbound(sOrder_Date);

            if (txt_Ship_Method.Text == "AIR" && txt_Ship_Type.Text == "수출")
                sReturn_Result = createXML_AIR_Outbound(sOrder_Date);
            
            if (txt_Ship_Method.Text == "AIR" && txt_Ship_Type.Text == "수입")
                sReturn_Result = createXML_AIR_Inbound(sOrder_Date);

            //=====
            return sReturn_Result;
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //createXML_File();
        }

        private string createXML_SEA_Outbound(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";

            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = ""; 
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_HBL_No.Text.Trim();
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference");

            if (rad_FCL.Checked == true)
                originatorOrderReference.InnerText = "Export-Ocean-FCL";
            else
                originatorOrderReference.InnerText = "Export-Ocean";

            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = txt_Vess_Voya.Text.Trim();
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = txt_ETD.Text.Trim();
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";
            XmlElement bk_no = _newXMLDoc.CreateElement("bk_no"); bk_no.InnerText = txt_Exp_Booking_No.Text.Trim();

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);
            _order_size_detail.AppendChild(bk_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_Pick_Comp_Time.Text.Trim() != "")
                sPickup_Time = txt_Pick_Comp_Time.Text.Trim().Substring(0, 2) + ":" + txt_Pick_Comp_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");
            
            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = txt_Pick_Comp.Text.Trim();
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_Pick_Comp_Addr.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_Pick_Comp_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_Pick_Comp_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = txt_Pick_Comp_Mobile.Text.Trim();
            

            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_Pick_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = txt_CFS_Name.Text.Trim();
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_CFS_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_CFS_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_CFS_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = ""; //===== 하차지 휴대전화 정보는 없음

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);
            
            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);
            
            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";

            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private string createXML_SEA_Outbound_FCL(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";

            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_HBL_No.Text.Trim();
            
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference");
            if (rad_FCL.Checked == true)
                originatorOrderReference.InnerText = "Export-Ocean-FCL";
            else
                originatorOrderReference.InnerText = "Export-Ocean";

            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = txt_Vess_Voya.Text.Trim();
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = txt_ETD.Text.Trim();
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";
            XmlElement bk_no = _newXMLDoc.CreateElement("bk_no"); bk_no.InnerText = txt_Exp_Booking_No.Text.Trim();

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);
            _order_size_detail.AppendChild(bk_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_Pick_Comp_Time.Text.Trim() != "")
                sPickup_Time = txt_Pick_Comp_Time.Text.Trim().Substring(0, 2) + ":" + txt_Pick_Comp_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");

            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = txt_Pick_Comp.Text.Trim();
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_Pick_Comp_Addr.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_Pick_Comp_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_Pick_Comp_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = txt_Pick_Comp_Mobile.Text.Trim();


            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_Pick_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = txt_CFS_Name.Text.Trim();
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_CFS_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_CFS_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_CFS_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = ""; //===== 하차지 휴대전화 정보는 없음

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);

            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);

            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";

            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private string createXML_SEA_Inbound(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";

            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_AI_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_AI_HBL_No.Text.Trim();
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference");

            if (rad_AI_FCL.Checked == true)
                originatorOrderReference.InnerText = "Import-Ocean_FCL";
            else
                originatorOrderReference.InnerText = "Import-Ocean";

            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_AI_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_AI_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_AI_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = "-";
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = "-";
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_AI_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";
            XmlElement bk_no = _newXMLDoc.CreateElement("bk_no"); bk_no.InnerText = txt_Imp_Booking_No.Text.Trim();

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);
            _order_size_detail.AppendChild(bk_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_OUT_Req_Time.Text.Trim() != "")
                sPickup_Time = txt_OUT_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_OUT_Req_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_AI_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_AI_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_AI_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");

            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = "-";
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_OUT_WH_Name.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_OUT_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_WH_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = "";            

            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_OUT_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = txt_AI_Down_Comp.Text.Trim();
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_AI_Down_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_AI_Down_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_AI_Down_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = txt_AI_Down_Mobile.Text.Trim();

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_AI_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_AI_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_AI_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_AI_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_AI_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_AI_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_AI_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);

            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);

            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";
            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private string createXML_SEA_Inbound_FCL(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";

            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_AI_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_AI_HBL_No.Text.Trim();
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference");
            
            if (rad_AI_FCL.Checked == true)
                originatorOrderReference.InnerText = "Import-Ocean-FCL";
            else
                originatorOrderReference.InnerText = "Import-Ocean";

            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_AI_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_AI_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_AI_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = "-";
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = "-";
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_AI_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";
            XmlElement bk_no = _newXMLDoc.CreateElement("bk_no"); bk_no.InnerText = txt_Imp_Booking_No.Text.Trim();

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);
            _order_size_detail.AppendChild(bk_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_OUT_Req_Time.Text.Trim() != "")
                sPickup_Time = txt_OUT_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_OUT_Req_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_AI_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_AI_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_AI_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");

            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = "-";
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_OUT_WH_Name.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_OUT_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_WH_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = "";

            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_OUT_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = txt_AI_Down_Comp.Text.Trim();
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_AI_Down_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_AI_Down_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_AI_Down_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = txt_AI_Down_Mobile.Text.Trim();

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_AI_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_AI_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_AI_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_AI_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_AI_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_AI_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_AI_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);

            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);

            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";
            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private string createXML_AIR_Outbound(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";
           
            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_HBL_No.Text.Trim();
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference"); originatorOrderReference.InnerText = "Export-Air";
            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = "-";
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = txt_AIRPort_ETD.Text.Trim();
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_Pick_Comp_Time.Text.Trim() != "")
                sPickup_Time = txt_Pick_Comp_Time.Text.Trim().Substring(0, 2) + ":" + txt_Pick_Comp_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");

            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = txt_Pick_Comp.Text.Trim();
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_Pick_Comp_Addr.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_Pick_Comp_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_Pick_Comp_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = txt_Pick_Comp_Mobile.Text.Trim();

            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_Pick_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = "인천공항/포맨해운항공";
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_AIRPort_Down_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_AIRPort_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_AIRPort_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = ""; //===== 하차지 휴대전화 정보는 없음

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);

            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);

            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";
            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private string createXML_AIR_Inbound(string sOrder_Date)
        {
            //=====
            int iRowHandle;
            string sReturn_Result;
            string sArrival_Notice, sDOC_Check, sBo_Check, sCu_Check, sEM_Up_Check, sEM_Down_Check;
            string sOrder_Date_S, sPickup_Time, sDown_Time;
            string sUnit, sHori, sVerti, sheight, sQTY, sWT, sSize;

            //=====
            sOrder_Date_S = sOrder_Date;
            sOrder_Date = Common.convert_Full_DateTime(sOrder_Date_S);

            //=====
            XmlDocument _newXMLDoc = new XmlDocument();

            //=====
            _newXMLDoc.AppendChild(_newXMLDoc.CreateXmlDeclaration("1.0", "UTF-8", null));
            XmlElement _createWorkOrder = _newXMLDoc.CreateElement("createWorkOrder");

            //=====
            XmlElement _workOrder = _newXMLDoc.CreateElement("WorkOrder");

            XmlElement originatorCode = _newXMLDoc.CreateElement("originatorCode"); originatorCode.InnerText = "포맨해운항공";
           
            //===== 수정 항목           
            XmlElement receiverCode = _newXMLDoc.CreateElement("receiverCode");
            if (cbo_Truck_Code.Text == "ABC로지스")
                receiverCode.InnerText = "ABCLOGIS";
            else if (cbo_Truck_Code.Text == "원더로지스")
                receiverCode.InnerText = "WONDERLOGIS"; //===== 원더로지스와 체크해야 하는 코드
            else
                receiverCode.InnerText = "";
            //=====

            XmlElement workOrderNumber = _newXMLDoc.CreateElement("workOrderNumber"); workOrderNumber.InnerText = txt_Booking_No.Text.Trim();
            XmlElement createdBy = _newXMLDoc.CreateElement("createdBy"); createdBy.InnerText = txt_AI_Regi_Comp_PIC.Text.Trim();
            XmlElement workOrderDate = _newXMLDoc.CreateElement("workOrderDate"); workOrderDate.InnerText = sOrder_Date;
            XmlElement houseAirWayBillNumber = _newXMLDoc.CreateElement("houseAirWayBillNumber"); houseAirWayBillNumber.InnerText = txt_AI_HBL_No.Text.Trim();
            XmlElement originatorOrderReference = _newXMLDoc.CreateElement("originatorOrderReference"); originatorOrderReference.InnerText = "Import-Air";
            XmlElement portOfLoading = _newXMLDoc.CreateElement("portOfLoading"); portOfLoading.InnerText = txt_AI_POL.Text.Trim();
            XmlElement portOfDischarge = _newXMLDoc.CreateElement("portOfDischarge"); portOfDischarge.InnerText = txt_AI_POD.Text.Trim();
            XmlElement shipper = _newXMLDoc.CreateElement("shipper"); shipper.InnerText = txt_AI_CUST_Name.Text.Trim();
            XmlElement shipname = _newXMLDoc.CreateElement("shipname"); shipname.InnerText = "-";
            XmlElement sailing_date = _newXMLDoc.CreateElement("sailing_date"); sailing_date.InnerText = "-";
            XmlElement comments = _newXMLDoc.CreateElement("comments"); comments.InnerText = mem_AI_Remark.Text.Trim();

            _workOrder.AppendChild(originatorCode);
            _workOrder.AppendChild(receiverCode);
            _workOrder.AppendChild(workOrderNumber);
            _workOrder.AppendChild(createdBy);
            _workOrder.AppendChild(workOrderDate);
            _workOrder.AppendChild(houseAirWayBillNumber);
            _workOrder.AppendChild(originatorOrderReference);
            _workOrder.AppendChild(portOfLoading);
            _workOrder.AppendChild(portOfDischarge);
            _workOrder.AppendChild(shipper);
            _workOrder.AppendChild(shipname);
            _workOrder.AppendChild(sailing_date);
            _workOrder.AppendChild(comments);

            _createWorkOrder.AppendChild(_workOrder);

            //=====
            XmlElement _order_size_detail = _newXMLDoc.CreateElement("order_size_detail");

            XmlElement ConTNumber = _newXMLDoc.CreateElement("ConTNumber"); ConTNumber.InnerText = "-";
            XmlElement ConTypeCode = _newXMLDoc.CreateElement("ConTypeCode"); ConTypeCode.InnerText = "-";
            XmlElement sealNumberList = _newXMLDoc.CreateElement("sealNumberList"); sealNumberList.InnerText = "-";
            XmlElement shipmentnumber = _newXMLDoc.CreateElement("shipmentnumber"); shipmentnumber.InnerText = "-";
            XmlElement ladd_in_no = _newXMLDoc.CreateElement("ladd_in_no"); ladd_in_no.InnerText = "-";

            _order_size_detail.AppendChild(ConTNumber);
            _order_size_detail.AppendChild(ConTypeCode);
            _order_size_detail.AppendChild(sealNumberList);
            _order_size_detail.AppendChild(shipmentnumber);
            _order_size_detail.AppendChild(ladd_in_no);

            _workOrder.AppendChild(_order_size_detail);

            //===== 화물 Size
            if (grd_List_View.RowCount > 0)
            {
                //=====
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_List_View.GetRowHandle(i);

                    sUnit = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["unit"]).ToString();
                    sHori = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["horizontal"]).ToString();
                    sVerti = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["vertical"]).ToString();
                    sheight = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["height"]).ToString();
                    sQTY = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["qty"]).ToString();
                    sWT = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["wt"]).ToString();
                    sSize = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["size"]).ToString();

                    //=====
                    XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                    XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = sUnit;
                    XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = sHori;
                    XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = sVerti;
                    XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = sheight;
                    XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = sQTY;
                    XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = sWT;
                    XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                    XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                    _size_deail.AppendChild(god_good);
                    _size_deail.AppendChild(god_width);
                    _size_deail.AppendChild(god_length);
                    _size_deail.AppendChild(god_height);
                    _size_deail.AppendChild(god_volume);
                    _size_deail.AppendChild(god_weight);
                    _size_deail.AppendChild(god_cbm);
                    _size_deail.AppendChild(weightUOM);

                    _order_size_detail.AppendChild(_size_deail);
                }
            }
            else
            {
                //=====
                XmlElement _size_deail = _newXMLDoc.CreateElement("size_deail");

                XmlElement god_good = _newXMLDoc.CreateElement("god_good"); god_good.InnerText = "-";
                XmlElement god_width = _newXMLDoc.CreateElement("god_width"); god_width.InnerText = "0";
                XmlElement god_length = _newXMLDoc.CreateElement("god_length"); god_length.InnerText = "0";
                XmlElement god_height = _newXMLDoc.CreateElement("god_height"); god_height.InnerText = "0";
                XmlElement god_volume = _newXMLDoc.CreateElement("god_volume"); god_volume.InnerText = "0";
                XmlElement god_weight = _newXMLDoc.CreateElement("god_weight"); god_weight.InnerText = "0";
                XmlElement god_cbm = _newXMLDoc.CreateElement("god_cbm"); god_cbm.InnerText = "0";
                XmlElement weightUOM = _newXMLDoc.CreateElement("weightUOM"); weightUOM.InnerText = "0";

                _size_deail.AppendChild(god_good);
                _size_deail.AppendChild(god_width);
                _size_deail.AppendChild(god_length);
                _size_deail.AppendChild(god_height);
                _size_deail.AppendChild(god_volume);
                _size_deail.AppendChild(god_weight);
                _size_deail.AppendChild(god_cbm);
                _size_deail.AppendChild(weightUOM);

                _order_size_detail.AppendChild(_size_deail);
            }

            //===== 픽업 정보
            if (txt_OUT_Req_Time.Text.Trim() != "")
                sPickup_Time = txt_OUT_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_OUT_Req_Time.Text.Trim().Substring(2, 2);
            else
                sPickup_Time = "-";

            if (txt_AI_Down_Req_Time.Text.Trim() != "")
                sDown_Time = txt_AI_Down_Req_Time.Text.Trim().Substring(0, 2) + ":" + txt_AI_Down_Req_Time.Text.Trim().Substring(2, 2);
            else
                sDown_Time = "-";

            XmlElement _stopList = _newXMLDoc.CreateElement("stopList");

            XmlElement _stop_1 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_1 = _newXMLDoc.CreateElement("stopType"); stopType_1.InnerText = "Pickup";
            XmlElement stopName_1 = _newXMLDoc.CreateElement("stopName"); stopName_1.InnerText = "-";
            XmlElement stopNumber_1 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_1.InnerText = "1";

            _stop_1.AppendChild(stopType_1);
            _stop_1.AppendChild(stopName_1);
            _stop_1.AppendChild(stopNumber_1);

            XmlElement _facility_1 = _newXMLDoc.CreateElement("facility");
            XmlElement address_1 = _newXMLDoc.CreateElement("address"); address_1.InnerText = txt_OUT_WH_Name.Text.Trim();
            XmlElement contactName_1 = _newXMLDoc.CreateElement("contactName"); contactName_1.InnerText = txt_OUT_PIC.Text.Trim();
            XmlElement contactPhone_1 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_1.InnerText = txt_WH_Tel.Text.Trim();
            XmlElement contactMobile_1 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_1.InnerText = ""; //==== 픽업지 정보는 없음

            _facility_1.AppendChild(address_1);
            _facility_1.AppendChild(contactName_1);
            _facility_1.AppendChild(contactPhone_1);
            _facility_1.AppendChild(contactMobile_1);

            XmlElement _appointmentList_1 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_1 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_1 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_1.InnerText = dtm_OUT_Req_DT.Text;
            XmlElement scheduled_Time_1 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_1.InnerText = sPickup_Time;

            _appointment_1.AppendChild(scheduled_Date_1);
            _appointment_1.AppendChild(scheduled_Time_1);

            //== 하차지 정보
            XmlElement _stop_2 = _newXMLDoc.CreateElement("stop");
            XmlElement stopType_2 = _newXMLDoc.CreateElement("stopType"); stopType_2.InnerText = "Delivery";
            XmlElement stopName_2 = _newXMLDoc.CreateElement("stopName"); stopName_2.InnerText = txt_AI_Down_Comp.Text.Trim();
            XmlElement stopNumber_2 = _newXMLDoc.CreateElement("stopNumber"); stopNumber_2.InnerText = "2";

            _stop_2.AppendChild(stopType_2);
            _stop_2.AppendChild(stopName_2);
            _stop_2.AppendChild(stopNumber_2);

            XmlElement _facility_2 = _newXMLDoc.CreateElement("facility");
            XmlElement address_2 = _newXMLDoc.CreateElement("address"); address_2.InnerText = txt_AI_Down_Addr.Text.Trim();
            XmlElement contactName_2 = _newXMLDoc.CreateElement("contactName"); contactName_2.InnerText = txt_AI_Down_PIC.Text.Trim();
            XmlElement contactPhone_2 = _newXMLDoc.CreateElement("contactPhone"); contactPhone_2.InnerText = txt_AI_Down_Tel.Text.Trim();
            XmlElement contactMobile_2 = _newXMLDoc.CreateElement("contactMobile"); contactMobile_2.InnerText = txt_AI_Down_Mobile.Text.Trim();

            _facility_2.AppendChild(address_2);
            _facility_2.AppendChild(contactName_2);
            _facility_2.AppendChild(contactPhone_2);
            _facility_2.AppendChild(contactMobile_2);

            XmlElement _appointmentList_2 = _newXMLDoc.CreateElement("appointmentList");

            XmlElement _appointment_2 = _newXMLDoc.CreateElement("appointment");
            XmlElement scheduled_Date_2 = _newXMLDoc.CreateElement("scheduled_Date"); scheduled_Date_2.InnerText = txt_AI_Down_Req_DT.Text;
            XmlElement scheduled_Time_2 = _newXMLDoc.CreateElement("scheduled_Time"); scheduled_Time_2.InnerText = sDown_Time;

            _appointment_2.AppendChild(scheduled_Date_2);
            _appointment_2.AppendChild(scheduled_Time_2);

            //===== Check 정보
            if (chk_AI_ETA.Checked == true)
                sArrival_Notice = "1";
            else
                sArrival_Notice = "0";

            if (chk_AI_Doc.Checked == true)
                sDOC_Check = "1";
            else
                sDOC_Check = "0";

            if (chk_AI_Bo.Checked == true)
                sBo_Check = "1";
            else
                sBo_Check = "0";

            if (chk_AI_Cu.Checked == true)
                sCu_Check = "1";
            else
                sCu_Check = "0";

            if (chk_AI_EM_Up.Checked == true)
                sEM_Up_Check = "1";
            else
                sEM_Up_Check = "0";

            if (chk_AI_EM_Down.Checked == true)
                sEM_Down_Check = "1";
            else
                sEM_Down_Check = "0";

            //===== Check 정보 XML
            XmlElement _check_statement = _newXMLDoc.CreateElement("check_statement");
            XmlElement arrival_report = _newXMLDoc.CreateElement("arrival_report"); arrival_report.InnerText = sArrival_Notice;
            XmlElement emergency_Load = _newXMLDoc.CreateElement("emergency_Load"); emergency_Load.InnerText = sEM_Up_Check;
            XmlElement emergency_getOff = _newXMLDoc.CreateElement("emergency_getOff"); emergency_getOff.InnerText = sEM_Down_Check;
            XmlElement document = _newXMLDoc.CreateElement("document"); document.InnerText = sDOC_Check;
            XmlElement bond = _newXMLDoc.CreateElement("bond"); bond.InnerText = sBo_Check;
            XmlElement customs = _newXMLDoc.CreateElement("customs"); customs.InnerText = sCu_Check;

            _check_statement.AppendChild(arrival_report);
            _check_statement.AppendChild(emergency_Load);
            _check_statement.AppendChild(emergency_getOff);
            _check_statement.AppendChild(document);
            _check_statement.AppendChild(bond);
            _check_statement.AppendChild(customs);

            //=====
            _workOrder.AppendChild(_stopList);

            _stopList.AppendChild(_stop_1);
            _stop_1.AppendChild(_facility_1);
            _stop_1.AppendChild(_appointmentList_1);
            _appointmentList_1.AppendChild(_appointment_1);

            _stopList.AppendChild(_stop_2);
            _stop_2.AppendChild(_facility_2);
            _stop_2.AppendChild(_appointmentList_2);
            _appointmentList_2.AppendChild(_appointment_2);

            _workOrder.AppendChild(_check_statement);

            //=====
            _newXMLDoc.AppendChild(_createWorkOrder);

            //=====
            sReturn_Result = "CreateWorkOrder_" + txt_Booking_No.Text.Trim() + ".xml";
            using (TextWriter sw = new StreamWriter(sReturn_Result, false, Encoding.Default)) //Set encoding
            {
                _newXMLDoc.Save(sw);
            }
            Application.DoEvents();

            //=====
            return sReturn_Result;
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            //=====
            string sCurr_Path;

            //=====
            sCurr_Path = Application.StartupPath.ToString();
        }

        private void cbo_Pick_Addr_List_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            txt_Pick_Comp_Addr.Text = cbo_Pick_Addr_List.Text.Trim();
        }

        private void cbo_Down_Addr_List_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            txt_AIRPort_Down_Addr.Text = cbo_Down_Addr_List.Text.Trim();
        }

        private void cmd_Get_OMS_Data_Click(object sender, EventArgs e)
        {
            //=====
            string sTemp_1, sTemp_2, sTruck_Code;

            //=====
            if (cbo_Truck_Code.Text == "ABC로지스")
                sTruck_Code = "ABC008";
            else if (cbo_Truck_Code.Text == "원더로지스")
                sTruck_Code = "WON189";
            else
                sTruck_Code = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sTemp_1 = txt_ABC_Order_No.Text;
            sTemp_2 = txt_Status.Text;

            //=====
            FormClear();

            //=====
            txt_ABC_Order_No.Text = sTemp_1;
            txt_Status.Text = sTemp_2;

            //===== Booking Data 에서 data 가져오기
            sub_Get_Booking_Data(txt_Booking_No.Text, sTruck_Code);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void txt_File_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_File.Text != "")
                chk_Doc.Checked = true;
            else
                chk_Doc.Checked = false;
        }

        private void txt_File_1_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_File_1.Text != "")
                chk_AI_Doc.Checked = true;
            else
                chk_AI_Doc.Checked = false;
        }

        

    }
}