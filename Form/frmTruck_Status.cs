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

using DevExpress.XtraEditors;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmTruck_Status : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_SI _frmBookingInput_SI = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput _frmBookingInput = null;

        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_1;

        //=====
        Point PanelMouseDownLocation;

        public frmTruck_Status()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable();

            cbo_Booking_Pickup.Text = "Booking Date";

            cbo_Truck_Code.Text = "ABC로지스";

        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("b_ref_no", typeof(string));
            _tbl.Columns.Add("hbl_no", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("cs_pic_name", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("edi_send_dt", typeof(string));
            _tbl.Columns.Add("b_pick_req_dt", typeof(string));
            _tbl.Columns.Add("down_req_dt", typeof(string));
            _tbl.Columns.Add("cust_name_1", typeof(string));
            _tbl.Columns.Add("target_nation", typeof(string));
            _tbl.Columns.Add("pick_comp", typeof(string));
            _tbl.Columns.Add("pick_req_time", typeof(string));
            _tbl.Columns.Add("down_palce", typeof(string));
            _tbl.Columns.Add("qty", typeof(string));
            _tbl.Columns.Add("wt", typeof(string));
            _tbl.Columns.Add("cbm", typeof(string));
            _tbl.Columns.Add("arr_notics", typeof(string));
            _tbl.Columns.Add("status", typeof(string));
            _tbl.Columns.Add("fm_amt", typeof(string));
            _tbl.Columns.Add("abc_amt", typeof(string));

            return _tbl;
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHPR/CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void grd_List_Click(object sender, EventArgs e)
        {

        }

        private void cmd_Truck_EDI_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string B_Ref_No, sShip_Method, sShip_Type, sSHPR_CNEE, sCS_PIC_Name;

           

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle < 0)
            {
                XtraMessageBox.Show("Please select data...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);                
                return;
            }

            B_Ref_No = grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString().Trim();
            sShip_Method = grd_List_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
            sShip_Type = grd_List_View.GetRowCellValue(iRowHandle, "ship_type").ToString().Trim();
            sSHPR_CNEE = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();
            sCS_PIC_Name = grd_List_View.GetRowCellValue(iRowHandle, "cs_pic_name").ToString().Trim();

            frmTruck_Input _frm = new frmTruck_Input();
            _frm.MdiParent = this.MdiParent;
            _frm.txt_Booking_No.Text = B_Ref_No;
            _frm.txt_Ship_Method.Text = sShip_Method;
            _frm.txt_Ship_Type.Text = sShip_Type;
            _frm.txt_SHPR_CNEE.Text = sSHPR_CNEE;
            _frm.cbo_Truck_Code.Text = cbo_Truck_Code.Text;
            
            _frm.Show();
            _frm.cmd_Search_Click(null, null);

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Hide();
            this.Close();
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            double Num;
            string sDate1, sDate2, sRef_No, sCUST_Name, sShip_Method = "", sShip_Type = "", sFM_Amount, sABC_Amount, sTruck_ID, sTruck_Code;
            string sSearch_Flag = "";

            //=====
            SqlDataReader dr_1 = null;
            SqlDataReader dr_2 = null;
            SqlDataReader dr_3 = null;
            SqlDataReader dr_4 = null;

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate1 == "" && sDate2 == "" && txt_Booking_No.Text.Trim() == "")
            {
                XtraMessageBox.Show("Search Booking Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            if (cbo_Truck_Code.Text.Trim() == "ABC로지스")
                sTruck_Code = "ABC008";
            else if (cbo_Truck_Code.Text.Trim() == "원더로지스")
                sTruck_Code = "WON189";
            else
                sTruck_Code = "ABC008";



            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            Common.grid_Clear(grd_List, _tbl);
            Application.DoEvents();

            //=====
            if (sDate1 != "" && sDate2 != "" && cbo_Booking_Pickup.Text.Trim() == "Booking Date") sSearch_Flag = "BOOKING_DATE";
            if (sDate1 != "" && sDate2 != "" && cbo_Booking_Pickup.Text.Trim() == "Pickup Date") sSearch_Flag = "PICKUP_DATE";

            if (txt_Booking_No.Text != "") sSearch_Flag = "BOOKING_NO";
            if (sDate1 != "" && sDate2 != "" && pop_Cust_ID.Text != "") sSearch_Flag = "CUSTOMER";
            if (sDate1 != "" && sDate2 != "" && pop_FM_CS.Text != "") sSearch_Flag = "CS";

            if (sSearch_Flag == "BOOKING_DATE") dr_1 = f_om_booking.get_Booking_1(sDate1, sDate2, sTruck_Code);
            if (sSearch_Flag == "PICKUP_DATE") dr_1 = f_om_booking.get_Booking_Pickup_Date(sDate1, sDate2, sTruck_Code);

            if (sSearch_Flag == "BOOKING_NO") dr_1 = f_om_booking.get_Booking_1(txt_Booking_No.Text, sTruck_Code);
            if (sSearch_Flag == "CUSTOMER") dr_1 = f_om_booking.get_Booking_1(sDate1, sDate2, pop_Cust_ID.Text, sSearch_Flag);
            if (sSearch_Flag == "CS") dr_1 = f_om_booking.get_Booking_1(sDate1, sDate2, pop_FM_CS.Text, sSearch_Flag);

            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    //=====
                    sRef_No = dr_1["B_REF_NO"].ToString().Trim();
                    sCUST_Name = dr_1["CUST_NAME"].ToString().Trim();
                    sTruck_ID = dr_1["TRUCK_ID"].ToString().Trim();

                    if (dr_1["SHIP_METHOD"].ToString().Trim() == "A")
                        sShip_Method = "AIR";
                    else
                    {
                        if (dr_1["FCL_LCL"].ToString().Trim() == "F")
                            sShip_Method = "FCL";
                        else
                            sShip_Method = "LCL";
                    }
                    
                    if (dr_1["SHIP_TYPE"].ToString().Trim() == "O") sShip_Type = "수출";
                    if (dr_1["SHIP_TYPE"].ToString().Trim() == "I") sShip_Type = "수입";
                    if (dr_1["SHIP_TYPE"].ToString().Trim() == "T") sShip_Type = "3자";
                    
                    //=====
                    if (sTruck_ID == sTruck_Code)
                    {
                        grd_List_View.AddNewRow();
                        iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                        grd_List_View.SetRowCellValue(iRowHandle, "b_ref_no", sRef_No);
                        grd_List_View.SetRowCellValue(iRowHandle, "hbl_no", dr_1["HBL_NO"].ToString().Trim());
                        grd_List_View.SetRowCellValue(iRowHandle, "ship_method", sShip_Method);
                        grd_List_View.SetRowCellValue(iRowHandle, "ship_type", sShip_Type);
                        grd_List_View.SetRowCellValue(iRowHandle, "cust_name", sCUST_Name);
                        grd_List_View.SetRowCellValue(iRowHandle, "cs_pic_name", dr_1["fm_cs_name"].ToString().Trim());

                        //===== Truck EDI Status Data 가져오기
                        dr_2 = f_om_truck_edi.get_Truck_EDI(sRef_No);
                        if (dr_2.HasRows)
                        {
                            //=====
                            dr_2.Read();

                            grd_List_View.SetRowCellValue(iRowHandle, "edi_send_dt", Common.convert_Full_DateTime(dr_2["EDI_SEND_DT"].ToString().Trim()));
                            grd_List_View.SetRowCellValue(iRowHandle, "b_pick_req_dt", Common.convert_Full_DateTime(dr_2["B_PICK_REQ_DT"].ToString().Trim() + dr_2["PICK_REQ_TIME"].ToString().Trim()));
                            grd_List_View.SetRowCellValue(iRowHandle, "down_req_dt", Common.convert_Full_DateTime(dr_2["DOWN_REQ_DT"].ToString().Trim() + dr_2["DOWN_REQ_TIME"].ToString().Trim()));
                            grd_List_View.SetRowCellValue(iRowHandle, "cust_name_1", dr_2["CUST_NAME"].ToString().Trim());
                            grd_List_View.SetRowCellValue(iRowHandle, "target_nation", dr_2["TARGET_NATION"].ToString().Trim());

                            if ((sShip_Method == "LCL" || sShip_Method == "AIR") && sShip_Type == "수출")
                            {
                                grd_List_View.SetRowCellValue(iRowHandle, "pick_comp", dr_2["PICK_COMP"].ToString().Trim());
                                //grd_List_View.SetRowCellValue(iRowHandle, "pick_req_time", dr_2["PICK_REQ_TIME"].ToString().Trim());

                                if (sShip_Method == "LCL" && sShip_Type == "수출")
                                    grd_List_View.SetRowCellValue(iRowHandle, "down_palce", dr_2["CFS_NAME"].ToString().Trim());

                                if (sShip_Method == "AIR" && sShip_Type == "수출")
                                    grd_List_View.SetRowCellValue(iRowHandle, "down_palce", dr_2["AIRPORT_DOWN_ADDR"].ToString().Trim());
                            }

                            if ((sShip_Method == "LCL" || sShip_Method == "AIR") && sShip_Type == "수입")
                            {
                                grd_List_View.SetRowCellValue(iRowHandle, "pick_comp", dr_2["WH_ADDR"].ToString().Trim());
                                grd_List_View.SetRowCellValue(iRowHandle, "pick_req_time", dr_2["OUT_REQ_TIME"].ToString().Trim());
                                grd_List_View.SetRowCellValue(iRowHandle, "down_palce", dr_2["DOWN_ADDR"].ToString().Trim());
                            }

                            if (dr_2["CHK_ETA"].ToString() == "Y")
                                grd_List_View.SetRowCellValue(iRowHandle, "arr_notics", "Y");

                            grd_List_View.SetRowCellValue(iRowHandle, "status", dr_2["STATUS"].ToString().Trim());

                            //===== 화물제원 가겨오기
                            dr_3 = f_om_truck_dim.get_Truck_DIM_Summary(sRef_No);
                            if (dr_3.HasRows)
                            {
                                //=====
                                dr_3.Read();

                                grd_List_View.SetRowCellValue(iRowHandle, "qty", dr_3["QTY"].ToString().Trim());
                                grd_List_View.SetRowCellValue(iRowHandle, "wt", dr_3["WT"].ToString().Trim());
                                grd_List_View.SetRowCellValue(iRowHandle, "cbm", dr_3["SIZE"].ToString().Trim());
                            }
                            dr_3.Close();

                        }
                        dr_2.Close();

                        //===== FM Amount 및 ABC 에서 보내온 Amount Display
                        sFM_Amount = ""; sABC_Amount = "";

                        if (sShip_Method == "AIR") dr_4 = f_om_booking_frt.get_Booking_frt(sRef_No, "ATHC");
                        if (sShip_Method == "FCL" || sShip_Method == "LCL") dr_4 = f_om_booking_frt.get_Booking_frt(sRef_No, "OTHC");
                        if (dr_4.HasRows)
                        {
                            dr_4.Read();
                            sFM_Amount = dr_4["BUYING"].ToString();
                        }
                        dr_4.Close();

                        if (double.TryParse(sFM_Amount, out Num) == true)
                            grd_List_View.SetRowCellValue(iRowHandle, "fm_amt", Common.convert_Number_Format(sFM_Amount));
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "fm_amt", sFM_Amount);

                        //==
                        dr_4 = f_om_truck_rcv_trk.get_Truck_RCV_TRK(sRef_No, "ACT", "02");
                        if (dr_4.HasRows)
                        {
                            dr_4.Read();
                            sABC_Amount = dr_4["ACT_AMOUNT"].ToString().Trim();
                        }
                        dr_4.Close();

                        if (sABC_Amount != "" && sABC_Amount != "-")
                            grd_List_View.SetRowCellValue(iRowHandle, "abc_amt", Common.convert_Number_Format(sABC_Amount));

                        //=====
                        Application.DoEvents();
                    }
                }
            }
            dr_1.Close();

            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = 0;
            Application.DoEvents();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null, sEDI_Send_Date = "", sEDI_Status = "";
            string sShip_Method = "", sShip_Type = "";

            int iRowHandle, iColumn;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            iColumn = grd_List_View.FocusedColumn.ColumnHandle;
            if (iRowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString();
                sEDI_Send_Date = grd_List_View.GetRowCellValue(iRowHandle, "edi_send_dt").ToString();

                sShip_Method = grd_List_View.GetRowCellValue(iRowHandle, "ship_method").ToString();
                sShip_Type = grd_List_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method.Trim() == "FCL" && sShip_Type == "수출" || sShip_Method.Trim() == "LCL" && sShip_Type == "수출")
                {
                    //=====
                    if (iColumn >= 0 && iColumn <= 5)
                    {
                        //===== Multi Window
                        if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                        if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                _frmBookingInput_SO = new frmBookingInput_SO();
                                _frmBookingInput_SO.MdiParent = this.MdiParent;
                                _frmBookingInput_SO.Show();
                                _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                _frmBookingInput_SO.MdiParent = this.MdiParent;
                                _frmBookingInput_SO.Show();
                                _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            frmBookingInput_SO frm = new frmBookingInput_SO();
                            frm.MdiParent = this.MdiParent;
                            frm.Show();
                            frm.txt_B_REF_No.Text = sB_REF_No;
                            frm.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        if (iColumn >= 6 && iColumn <= 17)
                            cmd_Truck_EDI_Click(null, null);

                        if (iColumn == 18)
                        {
                            //=====
                            Truck_Status_Form_Clear();

                            //=====
                            sEDI_Status = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString();
                            txt_Status.Text = sEDI_Status;
                            switch (sEDI_Status)
                            {
                                case "오더등록": { txt_Status.BackColor = Color.Black; break; }
                                case "오더등록완료": { txt_Status.BackColor = Color.Maroon; break; }
                                case "상차준비예정": { txt_Status.BackColor = Color.Teal; break; }
                                case "상차완료": { txt_Status.BackColor = Color.Green; break; }
                                case "하차준비예정": { txt_Status.BackColor = Color.Olive; break; }
                                case "하차완료": { txt_Status.BackColor = Color.Blue; break; }
                                case "오더취소": { txt_Status.BackColor = Color.Salmon; break; }
                                case "오더취소완료": { txt_Status.BackColor = Color.Red; break; }
                                default: { txt_Status.BackColor = Color.White; break; }
                            }

                            txt_Send_Date.Text = sEDI_Send_Date;

                            Disp_Truck_Tracing_Info(sB_REF_No);

                            pnl_Truck_Status.Location = new Point(457, 179);
                            pnl_Truck_Status.Visible = true;
                        }
                    }
                }
                else if (sShip_Method.Trim() == "AIR" && sShip_Type == "수출")
                {
                    //=====
                    if (iColumn >= 0 && iColumn <= 5)
                    {
                        //===== Multi Window
                        if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                        if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                _frmBookingInput_AO = new frmBookingInput_AO();
                                _frmBookingInput_AO.MdiParent = this.MdiParent;
                                _frmBookingInput_AO.Show();
                                _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                _frmBookingInput_AO.MdiParent = this.MdiParent;
                                _frmBookingInput_AO.Show();
                                _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            frmBookingInput_AO frm = new frmBookingInput_AO();
                            frm.MdiParent = this.MdiParent;
                            frm.Show();
                            frm.txt_B_REF_No.Text = sB_REF_No;
                            frm.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        if (iColumn >= 6 && iColumn <= 17)
                            cmd_Truck_EDI_Click(null, null);

                        if (iColumn == 18)
                        {
                            //=====
                            Truck_Status_Form_Clear();

                            //=====
                            sEDI_Status = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString();
                            txt_Status.Text = sEDI_Status;
                            switch (sEDI_Status)
                            {
                                case "오더등록": { txt_Status.BackColor = Color.Black; break; }
                                case "오더등록완료": { txt_Status.BackColor = Color.Maroon; break; }
                                case "상차준비예정": { txt_Status.BackColor = Color.Teal; break; }
                                case "상차완료": { txt_Status.BackColor = Color.Green; break; }
                                case "하차준비예정": { txt_Status.BackColor = Color.Olive; break; }
                                case "하차완료": { txt_Status.BackColor = Color.Blue; break; }
                                case "오더취소": { txt_Status.BackColor = Color.Salmon; break; }
                                case "오더취소완료": { txt_Status.BackColor = Color.Red; break; }
                                default: { txt_Status.BackColor = Color.White; break; }
                            }

                            txt_Send_Date.Text = sEDI_Send_Date;

                            Disp_Truck_Tracing_Info(sB_REF_No);

                            pnl_Truck_Status.Location = new Point(457, 179);
                            pnl_Truck_Status.Visible = true;
                        }
                    }
                }
                else if (sShip_Method.Trim() == "FCL" && sShip_Type == "수입" || sShip_Method.Trim() == "LCL" && sShip_Type == "수입") //===== SEA 수입 추가
                {
                    //=====
                    if (iColumn >= 0 && iColumn <= 5)
                    {
                        //===== Multi Window
                        if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
                        if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(_frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                _frmBookingInput_SI = new frmBookingInput_SI();
                                _frmBookingInput_SI.MdiParent = this.MdiParent;
                                _frmBookingInput_SI.Show();
                                _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                _frmBookingInput_SI.MdiParent = this.MdiParent;
                                _frmBookingInput_SI.Show();
                                _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            frmBookingInput_SI frm = new frmBookingInput_SI();
                            frm.MdiParent = this.MdiParent;
                            frm.Show();
                            frm.txt_B_REF_No.Text = sB_REF_No;
                            frm.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        if (iColumn >= 6 && iColumn <= 17)
                            cmd_Truck_EDI_Click(null, null);

                        if (iColumn == 18)
                        {
                            //=====
                            Truck_Status_Form_Clear();

                            //=====
                            sEDI_Status = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString();
                            txt_Status.Text = sEDI_Status;
                            switch (sEDI_Status)
                            {
                                case "오더등록": { txt_Status.BackColor = Color.Black; break; }
                                case "오더등록완료": { txt_Status.BackColor = Color.Maroon; break; }
                                case "상차준비예정": { txt_Status.BackColor = Color.Teal; break; }
                                case "상차완료": { txt_Status.BackColor = Color.Green; break; }
                                case "하차준비예정": { txt_Status.BackColor = Color.Olive; break; }
                                case "하차완료": { txt_Status.BackColor = Color.Blue; break; }
                                case "오더취소": { txt_Status.BackColor = Color.Salmon; break; }
                                case "오더취소완료": { txt_Status.BackColor = Color.Red; break; }
                                default: { txt_Status.BackColor = Color.White; break; }
                            }

                            txt_Send_Date.Text = sEDI_Send_Date;

                            Disp_Truck_Tracing_Info(sB_REF_No);

                            pnl_Truck_Status.Location = new Point(457, 179);
                            pnl_Truck_Status.Visible = true;
                        }
                    }
                }
                else //===== AIR 수입 (기존 로직)
                {
                    //=====
                    if (iColumn >= 0 && iColumn <= 5)
                    {
                        //===== Multi Window
                        if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
                        if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(_frmBookingInput.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                _frmBookingInput = new frmBookingInput();
                                _frmBookingInput.MdiParent = this.MdiParent;
                                _frmBookingInput.Show();
                                _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                _frmBookingInput.MdiParent = this.MdiParent;
                                _frmBookingInput.Show();
                                _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                                _frmBookingInput.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            frmBookingInput frm = new frmBookingInput();
                            frm.MdiParent = this.MdiParent;
                            frm.Show();
                            frm.txt_B_REF_No.Text = sB_REF_No;
                            frm.cmd_Search_Click();
                        }
                    }
                    else
                    {
                        if (iColumn >= 5 && iColumn <= 17)
                            cmd_Truck_EDI_Click(null, null);

                        if (iColumn == 18)
                        {
                            //=====
                            Truck_Status_Form_Clear();

                            //=====
                            sEDI_Status = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString();
                            txt_Status.Text = sEDI_Status;
                            switch (sEDI_Status)
                            {
                                case "오더등록": { txt_Status.BackColor = Color.Black; break; }
                                case "오더등록완료": { txt_Status.BackColor = Color.Maroon; break; }
                                case "상차준비예정": { txt_Status.BackColor = Color.Teal; break; }
                                case "상차완료": { txt_Status.BackColor = Color.Green; break; }
                                case "하차준비예정": { txt_Status.BackColor = Color.Olive; break; }
                                case "하차완료": { txt_Status.BackColor = Color.Blue; break; }
                                case "오더취소": { txt_Status.BackColor = Color.Salmon; break; }
                                case "오더취소완료": { txt_Status.BackColor = Color.Red; break; }
                                default: { txt_Status.BackColor = Color.White; break; }
                            }

                            txt_Send_Date.Text = sEDI_Send_Date;

                            Disp_Truck_Tracing_Info(sB_REF_No);

                            pnl_Truck_Status.Location = new Point(457, 179);
                            pnl_Truck_Status.Visible = true;
                        }
                    }
                }


            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void Truck_Status_Form_Clear()
        {
            //=====
            txt_Send_Date.Text = "";
            txt_Order_No.Text = "";
            txt_Order_Date.Text = "";

            txt_Up_Truck_No.Text = "";
            txt_Up_Truck_Tel.Text = "";
            txt_Up_Plan_Data.Text = "";
            txt_Up_Actual_Data.Text = "";

            txt_Down_Truck_No.Text = "";
            txt_Down_Truck_Tel.Text = "";
            txt_Down_Plan_Data.Text = "";
            txt_Down_Actual_Data.Text = "";

            txt_Status.Text = "";
        }

        private void Disp_Truck_Tracing_Info(string sBooking_No)
        {
            //=====
            string sPlan_Actual_flag, sT_Seq, sT_No, sT_Tel, sT_Date_Time;

            //=====
            SqlDataReader dr_1;

            //=====
            dr_1 = f_om_truck_rcv_main.get_Truck_RCV_Main(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Order_No.Text = dr_1["T_ORDER_NO"].ToString();

                if (dr_1["SEND_DT"].ToString() != "")
                    txt_Order_Date.Text = Common.convert_12_DateTime(dr_1["SEND_DT"].ToString());
            }
            dr_1.Close();

            dr_1 = f_om_truck_rcv_trk.get_Truck_RCV_TRK(sBooking_No);
            if (dr_1.HasRows)
            {

                while (dr_1.Read())
                {
                    //=====
                    sT_Seq = dr_1["SEQ"].ToString();
                    sPlan_Actual_flag = dr_1["T_TYPE"].ToString();
                    sT_No = dr_1["IN_CAR"].ToString();
                    sT_Tel = dr_1["IN_CAR_TEL"].ToString();
                    
                    sT_Date_Time = dr_1["PICK_ACT_DT"].ToString().Trim() + dr_1["PICK_ACT_TM"].ToString().Trim();
                    if (sT_Date_Time != "")
                    {
                        if (sT_Date_Time.Length >= 12)
                        {
                            sT_Date_Time = sT_Date_Time.Substring(0, 12);
                            sT_Date_Time = Common.convert_12_DateTime(sT_Date_Time);
                        }
                    }

                    if (sT_Seq == "01" && sPlan_Actual_flag == "SCH")
                    {
                        txt_Up_Truck_No.Text = sT_No;
                        txt_Up_Truck_Tel.Text = sT_Tel;
                        txt_Up_Plan_Data.Text = sT_Date_Time;
                    }

                    if (sT_Seq == "01" && sPlan_Actual_flag == "ACT")
                    {
                        txt_Up_Actual_Data.Text = sT_Date_Time;
                    }

                    if (sT_Seq == "02" && sPlan_Actual_flag == "SCH")
                    {
                        txt_Down_Truck_No.Text = sT_No;
                        txt_Down_Truck_Tel.Text = sT_Tel;
                        txt_Down_Plan_Data.Text = sT_Date_Time;
                    }

                    if (sT_Seq == "02" && sPlan_Actual_flag == "ACT")
                    {
                        txt_Down_Actual_Data.Text = sT_Date_Time;
                    }
                }
            }
            dr_1.Close();
        }

        private void dtm_Date1_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Booking_No.Text = "";

            if (dtm_Date1.Text != "")
            {
                if (dtm_Date1.Text.Substring(0, 1) == "0" || dtm_Date1.Text.Substring(0, 1) == "_") dtm_Date1.EditValue = null;
            }
        }

        private void dtm_Date2_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Booking_No.Text = "";

            if (dtm_Date2.Text != "")
            {
                if (dtm_Date2.Text.Substring(0, 1) == "0" || dtm_Date2.Text.Substring(0, 1) == "_") dtm_Date2.EditValue = null;
            }
        }

        private void txt_Booking_No_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            dtm_Date1.Text = ""; dtm_Date2.Text = "";
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data, sFM_Amount, sABC_Amount;

            //=====
            sFM_Amount = grd_List_View.GetRowCellDisplayText(e.RowHandle, "fm_amt");
            sABC_Amount = grd_List_View.GetRowCellDisplayText(e.RowHandle, "abc_amt");

            if (e.Column.FieldName == "fm_amt" || e.Column.FieldName == "abc_amt")
            {
                if (sFM_Amount != "" && sABC_Amount != "")
                {
                    if (sFM_Amount == sABC_Amount)
                    {
                        e.Appearance.ForeColor = Color.White;
                        e.Appearance.BackColor = Color.Blue;
                    }
                    else
                    {
                        e.Appearance.ForeColor = Color.White;
                        e.Appearance.BackColor = Color.Red;
                    }
                }
                else
                {
                    if (sABC_Amount != "")
                    {
                        e.Appearance.ForeColor = Color.White;
                        e.Appearance.BackColor = Color.Red;
                    }
                }
            }

            if (e.Column.FieldName == "status")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status");

                if (sCHK_Data == "오더등록")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Black;
                }

                if (sCHK_Data == "오더취소")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Salmon;
                }

                if (sCHK_Data == "오더취소완료")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Red;
                }

                if (sCHK_Data == "오더등록완료")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Maroon;
                }

                if (sCHK_Data == "상차준비예정")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Teal;
                }

                if (sCHK_Data == "상차완료")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Green;
                }

                if (sCHK_Data == "하차준비예정")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Olive;
                }

                if (sCHK_Data == "하차완료")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Blue;
                }
            }

            if (e.Column.FieldName == "edi_send_dt")
            {
                //=====   
                e.Appearance.ForeColor = Color.Blue;

                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status");
                if (sCHK_Data == "오더취소")
                {
                    //=====
                    e.Appearance.ForeColor = Color.Red;
                }
            }

        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Cust_ID.Text.Trim() == "")
                {
                    txt_Cust_Name.Text = "";
                    pop_FM_CS.Focus();
                    return;
                }
                else
                {
                    //=====
                    txt_Booking_No.Text = "";
                    pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";

                    //=====
                    dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                        dt_1.Clear();

                        pop_FM_CS.Focus();
                    }
                    else
                    {
                        XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txt_Cust_Name.Text = "";
                        pop_Cust_ID.Focus();
                    }
                    dt_1.Dispose();
                }
            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }

                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_1.Select(sArg_SQL_Text + " '%" + sArg_Key + "%' ");
            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_Help1.DataSource = dt_Imsi;
            }
        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_FM_CS.ClosePopup();
            //=====
            dt_1.Dispose();
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '25', '30', '35', '40' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void txt_Booking_No_Leave(object sender, EventArgs e)
        {
            //=====
            cmd_Search.Focus();
        }

        private void cmd_Status_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Truck_Status.Visible = false;
        }

        private void cmd_Truck_Web_Link_Click(object sender, EventArgs e)
        {
            //=====
            frmTruck_Web_Link _frm = new frmTruck_Web_Link();
            _frm.Show();
            _frm.cmd_Go_ABC_Web_Click(null, null);
        }

        private void pnl_Truck_Status_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Truck_Status.Left += e.X - PanelMouseDownLocation.X;
                pnl_Truck_Status.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void pnl_Truck_Status_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                cmd_Search.Focus();
                return;
            }
            else
            {
                //=====
                txt_Booking_No.Text = "";
                pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";

                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    cmd_Search.Focus();
                }
                else
                {
                    XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_FM_CS_Name.Text = "";
                    pop_FM_CS.Focus();
                }
                dt_1.Dispose();
            }
            
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void frmTruck_Status_Load(object sender, EventArgs e)
        {
            pop_FM_CS.Text = Common.comVarUserID;
            pop_FM_CS_Leave(null, null);

            cbo_Truck_Code.Text = "원더로지스";
        }


    }
}