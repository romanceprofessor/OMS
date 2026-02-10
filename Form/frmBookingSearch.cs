using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.IO;
using System.Data.SqlClient;
using Microsoft.Win32;

using DevExpress.XtraEditors;
using DevExpress.XtraEditors.Repository;
using DevExpress.XtraSplashScreen;

using OMS.SQL;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmBookingSearch : DevExpress.XtraEditors.XtraForm
    {
        //=====
        string regKey = "DevExpress\\XtraGrid\\Layouts\\BookingSearch\\" + Common.comVarUserID;

        //===== Multi Window
        frmBookingInput _frmBookingInput = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_SI _frmBookingInput_SI = null;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        SqlDataReader dr_1;
        DataTable _tbl = new DataTable();

        public frmBookingSearch()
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
            _tbl.Columns.Add("PROFIT_IMG", typeof(Image));
            _tbl.Columns.Add("CLOSE_IMG", typeof(Image));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("cnee_name", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("mbl_no", typeof(string));
            _tbl.Columns.Add("hbl_no", typeof(string));
            _tbl.Columns.Add("booking_no", typeof(string));
            _tbl.Columns.Add("po_no", typeof(string));
            _tbl.Columns.Add("pol_code", typeof(string));
            _tbl.Columns.Add("pod_code", typeof(string));
            _tbl.Columns.Add("direct_bl", typeof(string));
            _tbl.Columns.Add("fcl_lcl", typeof(string));
            _tbl.Columns.Add("carrier_name", typeof(string));
            _tbl.Columns.Add("vessel", typeof(string));
            _tbl.Columns.Add("voyage", typeof(string));
            _tbl.Columns.Add("coload_name", typeof(string));
            _tbl.Columns.Add("item_name", typeof(string));
            _tbl.Columns.Add("new_nomi", typeof(string));
            _tbl.Columns.Add("agent_code", typeof(string));
            _tbl.Columns.Add("agent_name", typeof(string));
            _tbl.Columns.Add("fr_term", typeof(string));
            _tbl.Columns.Add("pkg_qty", typeof(string));
            _tbl.Columns.Add("g_wt", typeof(string));
            _tbl.Columns.Add("dimension", typeof(string));
            _tbl.Columns.Add("port_1_d_code", typeof(string));
            _tbl.Columns.Add("port_1_a_code", typeof(string));
            _tbl.Columns.Add("port_1_etd", typeof(string));
            _tbl.Columns.Add("port_1_eta", typeof(string));
            _tbl.Columns.Add("fm_sales_id", typeof(string));
            _tbl.Columns.Add("fm_op_id", typeof(string));
            _tbl.Columns.Add("fm_cs_id", typeof(string));
            _tbl.Columns.Add("remark_1", typeof(string));
            _tbl.Columns.Add("remark_2", typeof(string));
            _tbl.Columns.Add("remark_3", typeof(string));
            _tbl.Columns.Add("remark_4", typeof(string));
            _tbl.Columns.Add("remark_5", typeof(string));
            _tbl.Columns.Add("cust_tel", typeof(string));
            _tbl.Columns.Add("booking_dt", typeof(string));
            _tbl.Columns.Add("w_dt", typeof(string));
            _tbl.Columns.Add("close_flag", typeof(string));
            _tbl.Columns.Add("profit", typeof(string));
            _tbl.Columns.Add("w_id", typeof(string));
            
            //_tbl.Columns.Add("REASON_IMG", typeof(Image));
            //_tbl.Columns.Add("OVERSEA_CS", typeof(string));
            //_tbl.Columns.Add("truck_id", typeof(string));
            //_tbl.Columns.Add("edi_send_dt", typeof(string));

            return _tbl;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Size = new Size(0, 0);
            this.Close();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sDate1 = null;
            string sDate2 = null;
            string sClose_Flag = null;
            string sProfit = null;
            string sMBL_No_List = "";
            string sHBL_No_List = "";
            
            //=====
            DataRow dt_row = null;
            SqlDataReader dr_master_list = null, dr_house_list = null;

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
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();
            Cursor.Current = Cursors.WaitCursor;

            grd_List.DataSource = null; 
            _tbl.Clear(); 
            grd_List.DataSource = _tbl;

            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();
            
            Application.DoEvents();
            
            //=====
            //if (sDate1 != "" && sDate1 != "" && cbo_Booking_ETD_ETA.Text == "Booking Date") sSearch_Flag = "BOOKING";
            //if (sDate1 != "" && sDate1 != "" && cbo_Booking_ETD_ETA.Text == "ETD Date") sSearch_Flag = "ETD";
            //if (sDate1 != "" && sDate1 != "" && cbo_Booking_ETD_ETA.Text == "ETA Date") sSearch_Flag = "ETA";
            //if (sDate1 != "" && sDate1 != "" && pop_Cust_ID.Text.Trim() != "") sSearch_Flag = "CUSTOMER";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_Sales.Text.Trim() != "") sSearch_Flag = "SALES";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_CS.Text.Trim() != "") sSearch_Flag = "CS";
            //if (sDate1 != "" && sDate1 != "" && pop_FM_OP.Text.Trim() != "") sSearch_Flag = "OP";
            //if (sDate1 != "" && sDate1 != "" && pop_POL.Text.Trim() != "") sSearch_Flag = "POL";
            //if (sDate1 != "" && sDate1 != "" && pop_POD.Text.Trim() != "") sSearch_Flag = "POD";

            //if (sSearch_Flag == "BOOKING") dr_1 = f_om_booking.getBooking_J(sDate1, sDate2);
            //if (sSearch_Flag == "ETD") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_Cust_ID.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "ETA") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_Cust_ID.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "CUSTOMER") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_Cust_ID.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "SALES") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_FM_Sales.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "CS") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_FM_CS.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "OP") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_FM_OP.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "POL") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_POL.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());
            //if (sSearch_Flag == "POD") dr_1 = f_om_booking.get_Booking_1_J(sDate1, sDate2, pop_POD.Text.Trim(), sSearch_Flag, cbo_Booking_ETD_ETA.Text.Trim());

            dr_1 = f_om_booking.get_Booking_Search(sDate1, sDate2, cbo_Booking_ETD_ETA.Text.Trim(), pop_Cust_ID.Text.Trim(), pop_FM_Sales.Text.Trim(), 
                                                   pop_FM_CS.Text.Trim(), pop_POL.Text.Trim(), pop_POD.Text.Trim(), txt_Booking_No.Text.Trim(), txt_B_REF_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sMBL_No_List = "";
                    sHBL_No_List = "";

                    //=====
                    dt_row = null;

                    //=====
                    dt_row = _tbl.NewRow();

                    dt_row["b_ref_no"] = dr_1["b_ref_no"].ToString().Trim();
                    dt_row["cust_name"] = dr_1["cust_name"].ToString().Trim();

                    dt_row["cnee_name"] = dr_1["cnee_name"].ToString().Trim();
                    dt_row["ship_method"] = dr_1["ship_method"].ToString().Trim();
                    dt_row["ship_type"] = dr_1["ship_type"].ToString().Trim();

                   
                    dr_master_list = f_om_booking.get_Master_Detail(dr_1["b_ref_no"].ToString().Trim(), dr_1["ship_method"].ToString().Trim());
                    if (dr_master_list.HasRows)
                    {
                        while (dr_master_list.Read())
                        {
                            if (dr_master_list["MBL_NO"].ToString().Trim() != null && dr_master_list["MBL_NO"].ToString().Trim() != "")
                            {

                                if (sMBL_No_List == "") 
                                    sMBL_No_List = dr_master_list["MBL_NO"].ToString().Trim();
                                else
                                    sMBL_No_List = sMBL_No_List + ", " + dr_master_list["MBL_NO"].ToString().Trim();
                            }
                        }
                    }
                    dr_master_list.Close();

                    dr_house_list = f_om_booking.get_House_Detail(dr_1["b_ref_no"].ToString().Trim(), "", dr_1["ship_method"].ToString().Trim());
                    if (dr_house_list.HasRows)
                    {
                        while (dr_house_list.Read())
                        {
                            if (sHBL_No_List == "") 
                                sHBL_No_List = dr_house_list["HBL_NO"].ToString().Trim();
                            else 
                                sHBL_No_List = sHBL_No_List + ", " + dr_house_list["HBL_NO"].ToString().Trim();
                        }
                    }
                    dr_house_list.Close();

                    dt_row["mbl_no"] = sMBL_No_List;
                    dt_row["hbl_no"] = sHBL_No_List;
                   
                    
                    dt_row["booking_no"] = dr_1["booking_no"].ToString().Trim();
                    dt_row["po_no"] = dr_1["po_no"].ToString().Trim();

                    dt_row["pol_code"] = dr_1["pol_code"].ToString().Trim();
                    dt_row["pod_code"] = dr_1["pod_code"].ToString().Trim();
                    dt_row["direct_bl"] = dr_1["direct_bl"].ToString().Trim();

                    dt_row["fcl_lcl"] = dr_1["fcl_lcl"].ToString().Trim();
                    dt_row["carrier_name"] = dr_1["carrier_name"].ToString().Trim();
                    dt_row["vessel"] = dr_1["vessel"].ToString().Trim();

                    dt_row["voyage"] = dr_1["voyage"].ToString().Trim();
                    dt_row["coload_name"] = dr_1["coload_name"].ToString().Trim();
                    dt_row["item_name"] = dr_1["item_name"].ToString().Trim();
                    dt_row["new_nomi"] = dr_1["new_nomi"].ToString().Trim();

                    dt_row["agent_code"] = dr_1["agent_code"].ToString().Trim();

                    dt_row["agent_name"] = dr_1["agent_name"].ToString().Trim();
                    dt_row["fr_term"] = dr_1["fr_term"].ToString().Trim();
                    dt_row["pkg_qty"] = dr_1["pkg_qty"].ToString().Trim();
                    dt_row["g_wt"] = dr_1["g_wt"].ToString().Trim();

                    dt_row["dimension"] = dr_1["dimension"].ToString().Trim();
                    dt_row["port_1_d_code"] = dr_1["port_1_d_code"].ToString().Trim();
                    dt_row["port_1_a_code"] = dr_1["port_1_a_code"].ToString().Trim();
                    dt_row["port_1_etd"] = dr_1["port_1_etd"].ToString().Trim();
                    dt_row["port_1_eta"] = dr_1["port_1_eta"].ToString().Trim();
                    dt_row["fm_sales_id"] = dr_1["fm_sales_id"].ToString().Trim();
                    dt_row["fm_op_id"] = dr_1["fm_op_id"].ToString().Trim();
                    dt_row["fm_cs_id"] = dr_1["fm_cs_id"].ToString().Trim();
                    dt_row["remark_1"] = dr_1["remark_1"].ToString().Trim();
                    dt_row["remark_2"] = dr_1["remark_2"].ToString().Trim();
                    dt_row["remark_3"] = dr_1["remark_3"].ToString().Trim();
                    dt_row["remark_4"] = dr_1["remark_4"].ToString().Trim();
                    dt_row["remark_5"] = dr_1["remark_5"].ToString().Trim();
                    dt_row["cust_tel"] = dr_1["cust_tel"].ToString().Trim();
                    dt_row["booking_dt"] = dr_1["booking_dt"].ToString().Trim();
                    dt_row["w_dt"] = dr_1["w_dt"].ToString().Trim();

                    _tbl.Rows.Add(dt_row);
                }
            }

            grd_List.DataSource = _tbl;

            grd_List_View.OptionsView.RowAutoHeight = false;

            // B_ADD_CUSTOMER CNEE NAME 추가
            //dt_2 = f_om_b_add_customer.get_booking_code();

            for (int i = 0; i <= grd_List_View.RowCount - 1; i++)
            {
                //=====
                //sRef_No = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["b_ref_no"]).ToString();
                sProfit = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["profit"]).ToString().Trim();
                if (sProfit != "")
                    grd_List_View.SetRowCellValue(i, "PROFIT_IMG", Properties.Resources.won);

                sClose_Flag = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["close_flag"]).ToString();
                if (sClose_Flag == "Y")
                    grd_List_View.SetRowCellValue(i, "CLOSE_IMG", Properties.Resources.Lock_3);
            }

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
                        grd_List_View.Columns["booking_dt"].GroupIndex = 1;
                        grd_List_View.Columns["port_1_etd"].GroupIndex = 2;
                        grd_List_View.Columns["port_1_eta"].GroupIndex = 3;
                        break;
                }
            }


            //grd_List_View.ClearSorting();

            //if (sSearch_Flag == "BOOKING")
            //{
            //    grd_List_View.Columns["booking_dt"].GroupIndex = 1;
            //    grd_List_View.Columns["booking_dt"].Caption = "Booking Date ";
            //    grd_List_View.Columns["booking_dt"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "CUSTOMER")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "Customer Name : " + txt_Cust_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "ETD")
            //{
            //    grd_List_View.Columns["port_1_etd"].GroupIndex = 1;
            //    grd_List_View.Columns["port_1_etd"].Caption = "ETD";
            //    grd_List_View.Columns["port_1_etd"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "ETA")
            //{
            //    grd_List_View.Columns["port_1_eta"].GroupIndex = 1;
            //    grd_List_View.Columns["port_1_eta"].Caption = "ETA";
            //    grd_List_View.Columns["port_1_eta"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "SALES")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "Sales Man : " + txt_FM_Sales_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "CS")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "C/S Man : " + txt_FM_CS_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "OP")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "O/P Man : " + txt_FM_OP_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "POL")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "POL : " + txt_POL_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}

            //if (sSearch_Flag == "POD")
            //{
            //    grd_List_View.Columns[sBooking_ETD_ETA].GroupIndex = 1;
            //    grd_List_View.Columns[sBooking_ETD_ETA].Caption = "POD : " + txt_POD_Name.Text.Trim();
            //    grd_List_View.Columns[sBooking_ETD_ETA].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            //    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            //}
            
            //=====
            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = -1;

            Application.DoEvents();
            //XtraMessageBox.Show("Search Completed...!   ", "[ Search ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            Cursor.Current = Cursors.Default;
            SplashScreenManager.CloseForm(false);
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = "";
            //string sWrite_By = "";
            
            string sShip_Method = "";
            string sShip_Type = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(rowHandle, "b_ref_no").ToString();
                //sWrite_By = grd_List_View.GetRowCellValue(rowHandle, "w_id").ToString();

                sShip_Method = grd_List_View.GetRowCellValue(rowHandle, "ship_method").ToString();
                sShip_Type = grd_List_View.GetRowCellValue(rowHandle, "ship_type").ToString();

                if (sShip_Method.Trim() == "S" && sShip_Type.Trim() == "O")
                {
                    if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                    if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_SO = new frmBookingInput_SO();
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmBookingInput_SO frm = new frmBookingInput_SO();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                        frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method.Trim() == "A" && sShip_Type.Trim() == "O")
                {
                    if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                    if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_AO = new frmBookingInput_AO();
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmBookingInput_AO frm = new frmBookingInput_AO();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                        frm.cmd_Search_Click(null, null);
                    }

                   
                }
                else if (sShip_Method.Trim() == "S" && sShip_Type.Trim() == "I")
                {
                    if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
                    if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput_SI = new frmBookingInput_SI();
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmBookingInput_SI frm = new frmBookingInput_SI();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                        frm.cmd_Search_Click(null, null);
                    }
                }
                else
                {
                    if (_frmBookingInput == null) _frmBookingInput = new frmBookingInput();
                    if (_frmBookingInput.IsDisposed == true) _frmBookingInput = new frmBookingInput();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput.GetType(), frmMain._Main_Frm))
                        {
                            _frmBookingInput = new frmBookingInput();
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.Show();
                            _frmBookingInput.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput.cmd_Search_Click();
                        }
                        else
                        {
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.Show();
                            _frmBookingInput.txt_B_REF_No.Text = sB_REF_No.Trim();
                            _frmBookingInput.cmd_Search_Click();
                        }
                    }
                    else
                    {
                        frmBookingInput frm = new frmBookingInput();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                        frm.cmd_Search_Click();
                    }

                   
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Excel_Download_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        //=======================================================================================================================
        //===== Sub Function ====================================================================================================
        //=======================================================================================================================
        private void GridClear()
        {
            //=====
            //_tbl.Clear();
            grd_List.DataSource = null;
            //grd_List.DataSource = _tbl;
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
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ OP PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                        
                    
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
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
             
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
            pop_POL.ClosePopup();
            pop_POD.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            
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
            //===== 해외영업, 국내영업
            //dt_1 = f_co_user.Get_USER_1(" '10', '15' ");
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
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

        private void pop_FM_Sales_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void pop_FM_CS_KeyDown(object sender, KeyEventArgs e)
        {
      
        }

        private void pop_FM_OP_KeyDown(object sender, KeyEventArgs e)
        {
            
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

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarOMS_Close_ACL != "Y")
            {
                XtraMessageBox.Show("There is not an authority...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (grd_List_View.SelectedRowsCount == 0)
            {
                XtraMessageBox.Show("Not Selected...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            rad_Lock.Checked = true;
            pnl_Close.Location = new Point(905, 0);
            pnl_Close.Visible = true;
        }

        private void cmd_Close_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Close.Visible = false;
        }

        private void cmd_Apply_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sB_REF_No = null;
            string cClose_YN = null;

            //=====
            if (rad_Lock.Checked == true)
                cClose_YN = "Y";
            else
                cClose_YN = "N";

            //=====
            for (int i = 0; i < grd_List_View.SelectedRowsCount; i++)
            {
                iRowHandle = Convert.ToInt32(grd_List_View.GetRowHandle(grd_List_View.GetSelectedRows()[i]));
                sB_REF_No = Convert.ToString(grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no"));

                if (sB_REF_No != "")
                {
                    f_om_booking.update_Close(sB_REF_No, cClose_YN);
                }
            }
            //=====
            cmd_Search_Click(null, null);
            //=====
            pnl_Close.Visible = false;
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "booking_dt" || e.Column.FieldName == "w_dt" || e.Column.FieldName == "port_1_etd" || e.Column.FieldName == "port_1_eta")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "") e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
            }

            if (e.Column.FieldName == "pkg_qty" || e.Column.FieldName == "g_wt" || e.Column.FieldName == "dimension")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,##0.##}", double.Parse(sTemp));
            }
        }

        private void frmBookingSearch_Shown(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Now.AddDays(-7).ToString("yyyyMMdd"));
            dtm_Date2.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));
            //=====
            if (Common.comVarUserDEPT == "운영팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀")
            {
                pop_FM_CS.Text = Common.comVarUserID;
                pop_FM_CS_KeyDown(null, new KeyEventArgs(Keys.Enter));
                cmd_Search_Click(null, null);
                return;
            }

            if (Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserDEPT == "영업팀")
            {
                pop_FM_Sales.Text = Common.comVarUserID;
                pop_FM_Sales_KeyDown(null, new KeyEventArgs(Keys.Enter));
                cmd_Search_Click(null, null);
                return;
            }

            if (Common.comVarUserDEPT == "항공팀" || Common.comVarUserDEPT == "해운수출팀" || Common.comVarUserDEPT == "해운수입팀")
            {
                pop_FM_OP.Text = Common.comVarUserID;
                pop_FM_OP_KeyDown(null, new KeyEventArgs(Keys.Enter));
                cmd_Search_Click(null, null);
                return;
            }

            //=====
            cmd_Search_Click(null, null);
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void frmBookingSearch_FormClosed(object sender, FormClosedEventArgs e)
        {
            //=====
            grd_List.MainView.SaveLayoutToRegistry(regKey);
        }

        private void frmBookingSearch_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Booking_ETD_ETA.Text = "Booking Date";

            //=====
            grd_List.MainView.RestoreLayoutFromRegistry(regKey);
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text.Trim() == "")
            {
                txt_Cust_Name.Text = "";
                pop_FM_Sales.Focus();
                return;
            }
            else
            {
                //=====
                //pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";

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
                    //pop_Cust_ID.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {

            //=====
            if (pop_FM_Sales.Text.Trim() == "")
            {
                txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Focus();
                return;
            }
            else
            {
                //=====
                //pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
                //pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
                //pop_POL.Text = ""; txt_POL_Name.Text = "";
                //pop_POD.Text = ""; txt_POD_Name.Text = "";

                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    //pop_FM_CS.Focus();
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
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                return;
            }
            else
            {
                //=====
                //pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
                //pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
                //pop_FM_OP.Text = ""; txt_FM_OP_Name.Text = "";
                //pop_POL.Text = ""; txt_POL_Name.Text = "";
                //pop_POD.Text = ""; txt_POD_Name.Text = "";

                //=====
                dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                    //pop_FM_OP.Focus();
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
            if (pop_FM_OP.Text.Trim() == "")
            {
                txt_FM_OP_Name.Text = "";
                cmd_Search.Focus();
                return;
            }
            else
            {
                //=====
                pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
                pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
                //pop_FM_OP.Text = ""; txt_FM_OP_Name.Text = "";
                pop_POL.Text = ""; txt_POL_Name.Text = "";
                pop_POD.Text = ""; txt_POD_Name.Text = "";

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
                }
                dt_1.Dispose();
            }
            
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data1, sCHK_Data2;

            //=====
            sCHK_Data1 = grd_List_View.GetRowCellDisplayText(e.RowHandle, "truck_id").ToString();
            sCHK_Data2 = grd_List_View.GetRowCellDisplayText(e.RowHandle, "edi_send_dt").ToString();

            if (sCHK_Data1 == "ABC008" && sCHK_Data2 == "")
            {
                //=====
                e.Appearance.ForeColor = Color.White;
                e.Appearance.BackColor = Color.Salmon;
            }
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POD.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POD.Text.Trim();
            }
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POL.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POL.Text.Trim();
            }
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "") { txt_POL_Name.Text = ""; return; }

            //=====
            dt_1 = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                //pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
                //pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
                //pop_FM_OP.Text = ""; txt_FM_OP_Name.Text = "";
                //pop_POD.Text = ""; txt_POD_Name.Text = "";

                txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POL.Text = "";
                txt_POL_Name.Text = "";
                //pop_POL.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "") { txt_POD_Name.Text = ""; return; }

            dt_1 = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                //pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
                //pop_FM_Sales.Text = ""; txt_FM_Sales_Name.Text = "";
                //pop_FM_CS.Text = ""; txt_FM_CS_Name.Text = "";
                //pop_FM_OP.Text = ""; txt_FM_OP_Name.Text = "";
                //pop_POL.Text = ""; txt_POL_Name.Text = "";

                txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POD.Text = "";
                txt_POD_Name.Text = "";
                //pop_POD.Focus();
            }
            dt_1.Dispose();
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

    }
}