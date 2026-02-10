using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

using OMS.SQL;
using Microsoft.Win32;
using System.IO;

namespace OMS.Form
{
    public partial class frmBookingStatus : DevExpress.XtraEditors.XtraForm
    {
        //===== 2016-09-22 김도연 레이아웃 Reg
        string regKey = "DevExpress\\XtraGrid\\Layouts\\BookingStatus\\" + Common.comVarUserID;

        //===== Multi Window
        frmBookingInput _frmBookingInput = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_SI _frmBookingInput_SI = null;

        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_1 = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;

        System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();

        public frmBookingStatus()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable(); 
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("b_ref_no", typeof(string));
            _tbl.Columns.Add("cust_code", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));

            _tbl.Columns.Add("reason_img", typeof(Image));
            _tbl.Columns.Add("close_img", typeof(Image));

            _tbl.Columns.Add("mbl_no", typeof(string));
            _tbl.Columns.Add("hbl_no", typeof(string));
            // 2016-06-13 김도연 Booking Number 추가
            _tbl.Columns.Add("booking_no", typeof(string));
            _tbl.Columns.Add("po_no", typeof(string));

            // 2016-06-07 김도연
            _tbl.Columns.Add("docu_c_tm", typeof(string));
            _tbl.Columns.Add("cargo_c_tm", typeof(string));
            _tbl.Columns.Add("port_1_etd", typeof(string));
            _tbl.Columns.Add("port_1_eta", typeof(string));

            // 2016-09-22 김도연
            _tbl.Columns.Add("vessel_name", typeof(string));
            _tbl.Columns.Add("pol_name", typeof(string));
            _tbl.Columns.Add("pod_name", typeof(string));

            // 2017-02-23 김도연
            _tbl.Columns.Add("carrier_name", typeof(string));
            _tbl.Columns.Add("coload_name", typeof(string));

            _tbl.Columns.Add("booking_dt", typeof(string));

            _tbl.Columns.Add("customs_img", typeof(Image));
            _tbl.Columns.Add("truck_img", typeof(Image));
            _tbl.Columns.Add("insu_img", typeof(Image));
            _tbl.Columns.Add("doc_img", typeof(Image));
            _tbl.Columns.Add("packing_img", typeof(Image));
            _tbl.Columns.Add("cfs_img", typeof(Image));

            _tbl.Columns.Add("mail_0_img", typeof(Image));
            _tbl.Columns.Add("mail_1_img", typeof(Image));
            _tbl.Columns.Add("mail_2_img", typeof(Image));
            _tbl.Columns.Add("mail_3_img", typeof(Image));
            _tbl.Columns.Add("mail_4_img", typeof(Image));

            _tbl.Columns.Add("fm_sales_id", typeof(string));
            _tbl.Columns.Add("fm_cs_id", typeof(string));
            _tbl.Columns.Add("fm_op_id", typeof(string));

            _tbl.Columns.Add("fcl_lcl", typeof(string));
            _tbl.Columns.Add("cont_qty", typeof(string));


            return _tbl;
        }

        private void pop_FM_OP_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '30', '35', '40' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ OP PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '25', '09' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            //dt_1 = f_co_user.Get_USER_1(" '10', '15' ");
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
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

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            string sDate1 = null;
            string sDate2 = null;
            string sRef_No = null;
            string sCUST_ID = null;
            string sCUST_Name = null;
            string sBooking_Date = null;
            string sReason_Flag = null;
            string sMBL_No_List = "";
            string sHBL_No_List = "";

            // 2016-06-07 김도연 Document Close Time , Cargo Close Time , ETD , ETA
            string sDoc_C_Time = null, sCargo_C_Time = null;
            string sETD_Port_1 = null, sETA_Port_1 = null;

            //====
            SqlDataReader dr_master_list = null, dr_house_list = null ;

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate1 == "" && sDate2 == "")
            {
                XtraMessageBox.Show("Search Booking Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents(); Application.DoEvents();

            grd_List.DataSource = null; _tbl.Clear(); grd_List.DataSource = _tbl;
            Application.DoEvents();

            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();
            Application.DoEvents();

            //=====
            //if (sDate1 != "" && sDate1 != "") sSearch_Flag = "BOOKING";
            //if (sDate1 != "" && sDate1 != "" && pop_Cust_ID.Text != "") sSearch_Flag = "CUSTOMER";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_Sales.Text != "") sSearch_Flag = "SALES";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_CS.Text != "") sSearch_Flag = "CS";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_OP.Text != "") sSearch_Flag = "OP";

            //if (sSearch_Flag == "BOOKING") dr_1 = f_om_booking.get_Booking_2(sDate1, sDate2, pop_Cust_ID.Text, sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "CUSTOMER") dr_1 = f_om_booking.get_Booking_2(sDate1, sDate2, pop_Cust_ID.Text, sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "SALES") dr_1 = f_om_booking.get_Booking_2(sDate1, sDate2, pop_FM_Sales.Text, sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "CS") dr_1 = f_om_booking.get_Booking_2(sDate1, sDate2, pop_FM_CS.Text, sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "OP") dr_1 = f_om_booking.get_Booking_2(sDate1, sDate2, pop_FM_OP.Text, sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());

            dr_1 = f_om_booking.get_Booking_3(sDate1, sDate2, pop_Cust_ID.Text, pop_FM_Sales.Text, pop_FM_CS.Text, pop_FM_OP.Text, cbo_Booking_ETD_ETA.Text.Trim(), txt_Booking_No.Text.Trim(),
                                              txt_B_REF_No.Text.Trim(), txt_Vessel_Name.Text.Trim());

            //=====
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    sMBL_No_List = "";
                    sHBL_No_List = "";

                    //=====
                    sRef_No = dr_1["B_REF_NO"].ToString().Trim();
                    sCUST_ID = dr_1["CUST_ID"].ToString().Trim();
                    sCUST_Name = dr_1["CUST_NAME"].ToString().Trim();

                    sBooking_Date = dr_1["BOOKING_DT"].ToString();
                    sBooking_Date = sBooking_Date.Substring(0, 4) + "-" + sBooking_Date.Substring(4, 2) + "-" + sBooking_Date.Substring(6, 2);

                    //=====
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "b_ref_no", sRef_No);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_code", sCUST_ID);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", sCUST_Name);
                    grd_List_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString().Trim());

                    if (dr_1["close_flag"].ToString().Trim() == "Y")
                        grd_List_View.SetRowCellValue(iRowHandle, "close_img", Properties.Resources.Lock_3);

                    sReason_Flag = f_om_booking_modi_reason.get_Booking_Modi_Reason_Count(sRef_No);
                    if (Int32.Parse(sReason_Flag) > 0)
                        grd_List_View.SetRowCellValue(iRowHandle, "reason_img", Properties.Resources.Paper_Pen);

                    if (dr_1["SHIP_METHOD"].ToString().Trim() == "A" || dr_1["SHIP_TYPE"].ToString().Trim() == "I")
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "mbl_no", dr_1["MBL_NO"].ToString());
                        grd_List_View.SetRowCellValue(iRowHandle, "hbl_no", dr_1["HBL_NO"].ToString());
                    }
                    else
                    {
                        dr_master_list = f_om_booking.get_Master_Detail(sRef_No, "S");
                        if (dr_master_list.HasRows)
                        {
                            while (dr_master_list.Read())
                            {
                                if (dr_master_list["MBL_NO"].ToString().Trim() != null && dr_master_list["MBL_NO"].ToString().Trim() != "")
                                {
                                    if (sMBL_No_List == "") sMBL_No_List = dr_master_list["MBL_NO"].ToString().Trim();
                                    if (sMBL_No_List != "") sMBL_No_List = sMBL_No_List + ", " + dr_master_list["MBL_NO"].ToString().Trim();
                                }
                            }
                        }
                        dr_master_list.Close();

                        dr_house_list = f_om_booking.get_House_Detail(sRef_No, "", "S");
                        if (dr_house_list.HasRows)
                        {
                            while (dr_house_list.Read())
                            {
                                if (sHBL_No_List == "") sHBL_No_List = dr_house_list["HBL_NO"].ToString().Trim();
                                if (sHBL_No_List != "") sHBL_No_List = sHBL_No_List + ", " + dr_house_list["HBL_NO"].ToString().Trim();
                            }
                        }
                        dr_house_list.Close();

                        grd_List_View.SetRowCellValue(iRowHandle, "mbl_no", sMBL_No_List);
                        grd_List_View.SetRowCellValue(iRowHandle, "hbl_no", sHBL_No_List);
                    }

                    //===== 2016-06-07 김도연 Document Close Time, Cargo Close Time, ETD, ETA 추가
                    sDoc_C_Time = dr_1["DOCU_C_TM"].ToString();
                    if (sDoc_C_Time.Trim() != "")
                        sDoc_C_Time = sDoc_C_Time.Substring(0, 4) + "-" + sDoc_C_Time.Substring(4, 2) + "-" + sDoc_C_Time.Substring(6, 2);
                    else
                        sDoc_C_Time = sDoc_C_Time.Replace("-", "");
                    grd_List_View.SetRowCellValue(iRowHandle, "docu_c_tm", sDoc_C_Time);

                    sCargo_C_Time = dr_1["CARGO_C_TM"].ToString();
                    if (sCargo_C_Time.Trim() != "")
                        sCargo_C_Time = sCargo_C_Time.Substring(0, 4) + "-" + sCargo_C_Time.Substring(4, 2) + "-" + sCargo_C_Time.Substring(6, 2);
                    else
                        sCargo_C_Time = sCargo_C_Time.Replace("-", "");
                    grd_List_View.SetRowCellValue(iRowHandle, "cargo_c_tm", sCargo_C_Time);
                    
                    sETD_Port_1 = dr_1["PORT_1_ETD"].ToString();
                    if (sETD_Port_1.Trim() != "")
                        sETD_Port_1 = sETD_Port_1.Substring(0, 4) + "-" + sETD_Port_1.Substring(4, 2) + "-" + sETD_Port_1.Substring(6, 2);
                    else
                        sETD_Port_1 = sETD_Port_1.Replace("-", "");
                    grd_List_View.SetRowCellValue(iRowHandle, "port_1_etd", sETD_Port_1);
                    
                    sETA_Port_1 = dr_1["PORT_1_ETA"].ToString();
                    if (sETA_Port_1.Trim() != "")
                        sETA_Port_1 = sETA_Port_1.Substring(0, 4) + "-" + sETA_Port_1.Substring(4, 2) + "-" + sETA_Port_1.Substring(6, 2);
                    else
                        sETA_Port_1 = sETA_Port_1.Replace("-", "");
                    grd_List_View.SetRowCellValue(iRowHandle, "port_1_eta", sETA_Port_1);

                    // 2016-09-22 김도연 POL POD 추가 
                    grd_List_View.SetRowCellValue(iRowHandle, "vessel_name", dr_1["VESSEL"].ToString());
                    grd_List_View.SetRowCellValue(iRowHandle, "pol_name", dr_1["POL_NAME"].ToString());
                    grd_List_View.SetRowCellValue(iRowHandle, "pod_name", dr_1["POD_NAME"].ToString());

                    // 2017-02-23 김도연 Carrier / Liner , Co-load 추가
                    grd_List_View.SetRowCellValue(iRowHandle, "carrier_name", dr_1["CARRIER_NAME"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "coload_name", dr_1["coload_name"].ToString().Trim());

                    grd_List_View.SetRowCellValue(iRowHandle, "fm_sales_id", dr_1["FM_SALES_ID"].ToString());
                    grd_List_View.SetRowCellValue(iRowHandle, "fm_cs_id", dr_1["FM_CS_ID"].ToString());
                    grd_List_View.SetRowCellValue(iRowHandle, "fm_op_id", dr_1["FM_OP_ID"].ToString());
                    grd_List_View.SetRowCellValue(iRowHandle, "booking_dt", sBooking_Date);

                    // 2016-06-13 김도연 Booking Number 추가
                    grd_List_View.SetRowCellValue(iRowHandle, "booking_no", dr_1["BOOKING_NO"].ToString());

                    grd_List_View.SetRowCellValue(iRowHandle, "po_no", dr_1["PO_NO"].ToString());

                    if (dr_1["SHIP_METHOD"].ToString().Trim() == "S")
                    {
                        switch (dr_1["FCL_LCL"].ToString().Trim())
                        {
                            case "F": grd_List_View.SetRowCellValue(iRowHandle, "fcl_lcl", "FCL"); break;
                            case "C": grd_List_View.SetRowCellValue(iRowHandle, "fcl_lcl", "LCL"); break;
                            case "L": grd_List_View.SetRowCellValue(iRowHandle, "fcl_lcl", "CONSOL"); break;
                            case "B": grd_List_View.SetRowCellValue(iRowHandle, "fcl_lcl", "BULK"); break;
                        }
                        grd_List_View.SetRowCellValue(iRowHandle, "cont_qty", dr_1["CNTR_QTY"].ToString());
                    }

                    //=====
                    dr_2 = f_om_job_check.get_Job_Check(sRef_No, sCUST_ID);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //===== Customs
                            if (dr_2["customs_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["customs_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "customs_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "customs_img", Properties.Resources.red_ball);
                            }

                            //===== Truck Arrangement
                            if (dr_2["truck_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["truck_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "truck_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "truck_img", Properties.Resources.red_ball);
                            }

                            //===== Insurance
                            if (dr_2["insu_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["insu_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "insu_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "insu_img", Properties.Resources.red_ball);
                            }

                            //===== Document
                            if (dr_2["doc_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["doc_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "doc_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "doc_img", Properties.Resources.red_ball);
                            }

                            //===== Packing
                            if (dr_2["packing_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["packing_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "packing_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "packing_img", Properties.Resources.red_ball);
                            }

                            //===== cfs
                            if (dr_2["cfs_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["cfs_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "cfs_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "cfs_img", Properties.Resources.red_ball);
                            }

                            //======
                            if (dr_2["mail_0_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["mail_0_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_0_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_0_img", Properties.Resources.red_ball);
                            }

                            //=====
                            if (dr_2["mail_1_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["mail_1_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_1_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_1_img", Properties.Resources.red_ball);
                            }

                            if (dr_2["mail_2_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["mail_2_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_2_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_2_img", Properties.Resources.red_ball);
                            }

                            if (dr_2["mail_3_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["mail_3_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_3_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_3_img", Properties.Resources.red_ball);
                            }

                            if (dr_2["mail_4_chk"].ToString().Trim() == "Y")
                            {
                                if (dr_2["mail_4_act"].ToString().Trim() == "Y")
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_4_img", Properties.Resources.blue_ball);
                                else
                                    grd_List_View.SetRowCellValue(iRowHandle, "mail_4_img", Properties.Resources.red_ball);
                            }
                        }
                    }
                    dr_2.Close();
                  
                }
            }
            dr_1.Close();

            //=====
            grd_List_View.Columns["booking_dt"].Caption = "Booking Date";
            grd_List_View.Columns["port_1_etd"].Caption = "ETD";
            grd_List_View.Columns["port_1_eta"].Caption = "ETA";

            if (chk_Group.Checked == true)
            {
                switch (cbo_Booking_ETD_ETA.Text.Trim())
                {
                    case "Booking Date":
                        grd_List_View.Columns["booking_dt"].GroupIndex = 1;
                        grd_List_View.Columns["booking_dt"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;

                        break;

                    case "ETD Date":
                        grd_List_View.Columns["port_1_etd"].GroupIndex = 1;
                        grd_List_View.Columns["port_1_etd"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;

                        break;

                    case "ETA Date":
                        grd_List_View.Columns["port_1_eta"].GroupIndex = 1;
                        grd_List_View.Columns["port_1_eta"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;

                        break;

                    default:
                        grd_List_View.Columns["booking_dt"].GroupIndex = -1;
                        grd_List_View.Columns["port_1_etd"].GroupIndex = -1;
                        grd_List_View.Columns["port_1_eta"].GroupIndex = -1;

                        break;
                }
            }

            //=====
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.FocusedRowHandle = -1;

            Application.DoEvents();
            //XtraMessageBox.Show("Search Completed...!   ", "[ Search ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            SplashScreenManager.CloseForm(false); Application.DoEvents();
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close(); Application.DoEvents();
        }

        private void frmBookingStatus_Shown(object sender, EventArgs e)
        {
            //=====
            //dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMM") + "01");
            dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Now.AddDays(-7).ToString("yyyyMMdd"));
            dtm_Date2.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));
           
            //=====
            if (Common.comVarUserDEPT == "운영팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀")
            {
                pop_FM_CS.Text = Common.comVarUserID;
                pop_FM_CS_Leave(null, null);
                cmd_Search_Click(null, null);
                return;
            }

            if (Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserDEPT == "영업팀")
            {
                pop_FM_Sales.Text = Common.comVarUserID;
                pop_FM_Sales_Leave(null, null);
                cmd_Search_Click(null, null);
                return;
            }

            if (Common.comVarUserDEPT == "항공팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀")
            {
                pop_FM_OP.Text = Common.comVarUserID;
                pop_FM_OP_Leave(null, null);
                cmd_Search_Click(null, null);
                return;
            }

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_D_Mail_ButtonClick(object sender, DevExpress.XtraEditors.Controls.ButtonPressedEventArgs e)
        {
            ////=====
            //int iRowHandle;
            //string sREF_No, sCust_ID, sCust_Name;
            //string sMail_Addr = null;
            //string sMail_Receiver = null;
            //string sMail_CC = null;
            //string sSalesID = null;
            //string sHBL_No = null;
            //string sPOL = null;
            //string sPOD = null;
            //string sCargo_Detail = null;
            //string sContents = null;

            ////=====
            //iRowHandle = grd_List_View.FocusedRowHandle;

            //sREF_No = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["b_ref_no"]).ToString();
            //sCust_ID = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["cust_id"]).ToString();
            //sHBL_No = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["hbl_no"]).ToString();
            //sPOL = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["d_port"]).ToString();
            //sPOD = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["a_port"]).ToString();
            //sCargo_Detail = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns["cargo_detail"]).ToString();
            //sContents = "상기 선적 건이 " + " 에 On Board 및 출항 하였음을 통보 드립니다.";

            ////=====
            //if (sREF_No != "")
            //{
            //    //===== 
            //    frmMail_Send _frm = new frmMail_Send(this);
            //    _frm.lst_Receiver.Items.Clear();
            //    _frm.lst_CC.Items.Clear();

            //    //===== 고객 전달 Mail 
            //    dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);

            //    for (int i = 0; i < dt_1.Rows.Count; i++)
            //    {
            //        sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
            //        sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
            //        if (sMail_Addr != "")
            //            _frm.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
            //    }
            //    dt_1.Dispose();

            //    //===== FORMAN 영업사운 mail
            //    dt_1 = f_co_customer.get_Customer(sCust_ID);
            //    sCust_Name = dt_1.Rows[0]["CUST_ENAME"].ToString().Trim();
            //    sSalesID = dt_1.Rows[0]["SALESMAN"].ToString().Trim();
            //    dt_1.Dispose();

            //    _frm.lbl_CUST_ID.Text = "[ " + sCust_ID + " : " + sCust_Name + " ]";

            //    dt_1 = f_co_user.Get_USER(sSalesID);
            //    sMail_CC = dt_1.Rows[0]["EMAIL"].ToString().Trim();
            //    dt_1.Dispose();

            //    if (Common.comVarUserEMail != "")
            //        _frm.lst_CC.Items.Add("[" + Common.comVarUser_K_Name + "] " + Common.comVarUserEMail);

            //    if (sMail_CC != "")
            //        _frm.lst_CC.Items.Add("[" + sSalesID + "] " + sMail_CC);

            //    //===== Subject
            //    _frm.txt_Subject.Text = "On Board Shipment Advice";

            //    //===== Contents
            //    _frm.txt_HBL_No.Text = sHBL_No;
            //    _frm.txt_POL.Text = sPOL;
            //    _frm.txt_POD.Text = sPOD;
            //    _frm.txt_Cargo_Detail.Text = sCargo_Detail;
            //    _frm.txt_Contents.Text = sContents;

            //    //=====
            //    _frm.Size = new System.Drawing.Size(677, 589);
            //    _frm.ShowDialog();
            //}

        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;
            string sShip_Method = "", sShip_Type = "";

            int iRowHandle, iColumn;
            //=====
            Cursor.Current = Cursors.WaitCursor;
            
            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            iColumn = grd_List_View.FocusedColumn.ColumnHandle;
            //MessageBox.Show("column=" + iColumn);
            if (iRowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString();

                sShip_Method = grd_List_View.GetRowCellValue(iRowHandle, "ship_method").ToString();
                sShip_Type = grd_List_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method.Trim() == "S" && sShip_Type.Trim() == "O")
                {
                    //=====
                    if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                    if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_SO = new frmBookingInput_SO();
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_SO.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_SO.tab_Booking.SelectedTabPage = _frmBookingInput_SO.tab_Process;
                            else
                                _frmBookingInput_SO.tab_Booking.SelectedTabPage = _frmBookingInput_SO.tab_Main;
                        }
                        else
                        {
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_SO.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_SO.tab_Booking.SelectedTabPage = _frmBookingInput_SO.tab_Process;
                            else
                                _frmBookingInput_SO.tab_Booking.SelectedTabPage = _frmBookingInput_SO.tab_Main;
                        }

                    }
                    else
                    {
                        frmBookingInput_SO frm = new frmBookingInput_SO();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No;
                        frm.cmd_Search_Click(null, null);

                        if (iColumn >= 20 && iColumn <= 30)
                            frm.tab_Booking.SelectedTabPage = frm.tab_Process;
                        else
                            frm.tab_Booking.SelectedTabPage = frm.tab_Main;
                    }
                   
                }
                else if (sShip_Method.Trim() == "A" && sShip_Type.Trim() == "O")
                {
                    //=====
                    if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                    if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_AO = new frmBookingInput_AO();
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_AO.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_AO.tab_Booking.SelectedTabPage = _frmBookingInput_AO.tab_Process;
                            else
                                _frmBookingInput_AO.tab_Booking.SelectedTabPage = _frmBookingInput_AO.tab_Main;
                        }
                        else
                        {
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_AO.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_AO.tab_Booking.SelectedTabPage = _frmBookingInput_AO.tab_Process;
                            else
                                _frmBookingInput_AO.tab_Booking.SelectedTabPage = _frmBookingInput_AO.tab_Main;
                        }
                    }
                    else
                    {
                        frmBookingInput_AO frm = new frmBookingInput_AO();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No;
                        frm.cmd_Search_Click(null, null);

                        if (iColumn >= 20 && iColumn <= 30)
                            frm.tab_Booking.SelectedTabPage = frm.tab_Process;
                        else
                            frm.tab_Booking.SelectedTabPage = frm.tab_Main;
                    }
                  
                }
                else if (sShip_Method.Trim() == "S" && sShip_Type.Trim() == "I")
                {
                    //=====
                    if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
                    if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_SI = new frmBookingInput_SI();
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_SI.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_SI.tab_Booking.SelectedTabPage = _frmBookingInput_SI.tab_Process;
                            else
                                _frmBookingInput_SI.tab_Booking.SelectedTabPage = _frmBookingInput_SI.tab_Main;
                        }
                        else
                        {
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput_SI.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput_SI.tab_Booking.SelectedTabPage = _frmBookingInput_SI.tab_Process;
                            else
                                _frmBookingInput_SI.tab_Booking.SelectedTabPage = _frmBookingInput_SI.tab_Main;
                        }

                    }
                    else
                    {
                        frmBookingInput_SO frm = new frmBookingInput_SO();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No;
                        frm.cmd_Search_Click(null, null);

                        if (iColumn >= 20 && iColumn <= 30)
                            frm.tab_Booking.SelectedTabPage = frm.tab_Process;
                        else
                            frm.tab_Booking.SelectedTabPage = frm.tab_Main;
                    }

                }
                else
                {
                    //=====
                    if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
                    if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput = new frmBookingInput();
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.Show();
                            _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput.tab_Booking.SelectedTabPage = _frmBookingInput.tab_Process;
                            else
                                _frmBookingInput.tab_Booking.SelectedTabPage = _frmBookingInput.tab_Main;
                        }
                        else
                        {
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.Show();
                            _frmBookingInput.txt_B_REF_No.Text = sB_REF_No;
                            _frmBookingInput.cmd_Search_Click(null, null);

                            if (iColumn >= 20 && iColumn <= 30)
                                _frmBookingInput.tab_Booking.SelectedTabPage = _frmBookingInput.tab_Process;
                            else
                                _frmBookingInput.tab_Booking.SelectedTabPage = _frmBookingInput.tab_Main;
                        }
                    }
                    else
                    {
                        frmBookingInput frm = new frmBookingInput();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No;
                        frm.cmd_Search_Click();

                        if (iColumn >= 20 && iColumn <= 30)
                            frm.tab_Booking.SelectedTabPage = frm.tab_Process;
                        else
                            frm.tab_Booking.SelectedTabPage = frm.tab_Main;
                    }

                   
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE","CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ OP PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }

                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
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
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                case "[ OP PIC USER CODE ]": { pop_FM_OP.Text = sCode; break; }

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
            pop_FM_Sales.ClosePopup();
            pop_FM_CS.ClosePopup();
            pop_FM_OP.ClosePopup();
            //=====
            dt_1.Dispose();
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_OP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_OP.Properties.PopupControl = pop_Help1;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void cmd_Time_Click(object sender, EventArgs e)
        {
            if (lbl_Timer.Text == "Timer Start")
            {
                timer.Stop();
                lbl_Timer.Text = "Timer Stop";
                XtraMessageBox.Show("Timer Stop...   ", "[ Info ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                //=====
                frmStatus_T_Setting frm = new frmStatus_T_Setting();
                timer.Interval = Convert.ToInt32(frm.sTime + "000");
                timer.Tick += new EventHandler(timer_Tick);

                timer.Start();

                lbl_Timer.Text = "Timer Start";
                XtraMessageBox.Show("Timer Start...   ", "[ Info ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            
        }

        void timer_Tick(object sender, EventArgs e)
        {
            cmd_Search_Click(null, null);
        }

        private void frmBookingStatus_FormClosed(object sender, FormClosedEventArgs e)
        {
            timer.Stop();
            lbl_Timer.Text = "";

            //=====
            grd_List.MainView.SaveLayoutToRegistry(regKey);
        }

        private void frmBookingStatus_Load(object sender, EventArgs e)
        {
            cbo_Booking_ETD_ETA.Text = "Booking Date";

            //=====
            grd_List.MainView.RestoreLayoutFromRegistry(regKey);
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {

            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                pop_FM_Sales.Focus();
                return;
            }
            else
            {
                
                //=====
                dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                    dt_1.Clear();

                    pop_FM_Sales.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txt_Cust_Name.Text = "";
                }
                dt_1.Dispose();
            }
            
        }

        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_Sales.Text == "")
            {
                txt_FM_Sales_Name.Text = "";
                return;
            }
            else
            {
               
                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    pop_FM_CS.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Sales Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_FM_Sales_Name.Text = "";
                }
                dt_1.Dispose();
            }
            
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====

            if (pop_FM_CS.Text == "")
            {
                txt_FM_CS_Name.Text = "";
                pop_FM_OP.Focus();
                return;
            }
            else
            {
               
                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    pop_FM_OP.Focus();
                }
                else
                {
                    XtraMessageBox.Show("C/S Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_FM_CS_Name.Text = "";
                }
                dt_1.Dispose();
            }
            
        }

        private void pop_FM_OP_Leave(object sender, EventArgs e)
        {
            //=====

            if (pop_FM_OP.Text == "")
            {
                txt_FM_OP_Name.Text = "";
                cmd_Search.Focus();
                return;
            }
            else
            {
               
                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_OP.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_OP_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    cmd_Search.Focus();
                }
                else
                {
                    XtraMessageBox.Show("O/P Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_FM_OP_Name.Text = "";
                    pop_FM_OP.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void cmd_G_Open_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.ExpandAllGroups();
        }

        private void cmd_G_Close_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.CollapseAllGroups();
        }

        private void cmd_Excel_Download_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Booking_Status" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        private void VerifyFileProduced(string fileName, string TypeFile)
        {
            //=====
            FileInfo fileInfo = new FileInfo(fileName);
            if (fileInfo.Exists)
            {
                MessageBox.Show("Excel File completed...! ", "Data Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Data Not Saved", "File Not Saved", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        
        
    }
}