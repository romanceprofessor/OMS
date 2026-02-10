using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;

using F_LOGIS_CODE.CommonA;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmBookingStatus_1 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_SO _frmBookingInput_SO = null;
        frmBookingInput_SI _frmBookingInput_SI = null;
        frmBookingInput_AO _frmBookingInput_AO = null;
        frmBookingInput _frmBookingInput = null;

        //=====
        DataTable _tbl = new DataTable();

        public frmBookingStatus_1()
        {
            //=====
            InitializeComponent();

            //=====
            grd_List.DataSource = CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("booking_no", typeof(string));
            _tbl.Columns.Add("ship_method", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("shpr_name", typeof(string));
            _tbl.Columns.Add("pickup_date", typeof(string));
            _tbl.Columns.Add("doc_date", typeof(string));
            _tbl.Columns.Add("etd", typeof(string));
            _tbl.Columns.Add("eta", typeof(string));
            _tbl.Columns.Add("p_confirm", typeof(Boolean));
            _tbl.Columns.Add("d_doc", typeof(Boolean));
            _tbl.Columns.Add("d_sr", typeof(Boolean));
            _tbl.Columns.Add("d_edi", typeof(Boolean));
            _tbl.Columns.Add("e_etd", typeof(Boolean));
            _tbl.Columns.Add("e_req", typeof(Boolean));
            _tbl.Columns.Add("e_iss", typeof(Boolean));
            _tbl.Columns.Add("e_tran", typeof(Boolean));
            _tbl.Columns.Add("e_prealert", typeof(Boolean));
            _tbl.Columns.Add("cs_pic_name", typeof(string));
            _tbl.Columns.Add("w_dt", typeof(string));

            return _tbl;
        }

        private void frmBookingStatus_1_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
            dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, iRow_Count;
            string sDate1, sDate2, sBooking_No, sCUST_Name, sPickup_Date, sDOC_Date, sETD, sETA;

            //=====
            SqlDataReader dr_1, dr_2;
            DataTable dt_1 = new DataTable();

            //=====
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();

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
            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            //=====
            dr_1 = f_om_booking.get_Booking(sDate1, sDate2);

            dt_1.Clear();
            dt_1.Load(dr_1);
            iRow_Count = dt_1.Rows.Count;
            dr_1.Close();
            dt_1.Dispose();

            pro_Bar.Visible = true;
            pro_Bar.EditValue = 0;
            pro_Bar.Properties.Maximum = iRow_Count;

            dr_1 = f_om_booking.get_Booking(sDate1, sDate2);
            if (dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString().Trim();
                    sCUST_Name = dr_1["CUST_NAME"].ToString().Trim();
                    
                    sPickup_Date = dr_1["PICKUP_TM"].ToString().Trim();
                    if (sPickup_Date != "" && sPickup_Date.Length >= 8)
                    {
                        sPickup_Date = sPickup_Date.Substring(0, 8);
                        sPickup_Date = Common.convert_8_DateTime(sPickup_Date);
                    }

                    sDOC_Date = dr_1["DOCU_C_TM"].ToString().Trim();
                    if (sDOC_Date != "" && sDOC_Date.Length >= 8)
                    {
                        sDOC_Date = sDOC_Date.Substring(0, 8);
                        sDOC_Date = Common.convert_8_DateTime(sDOC_Date);
                    }

                    sETD = dr_1["PORT_1_ETD"].ToString().Trim();
                    if (sETD != "") sETD = Common.convert_8_DateTime(sETD);

                    sETA = dr_1["PORT_1_ETA"].ToString().Trim();
                    if (sETA != "") sETA = Common.convert_8_DateTime(sETA);

                    //=====
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_List_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "shpr_name", sCUST_Name);

                    grd_List_View.SetRowCellValue(iRowHandle, "pickup_date", sPickup_Date);
                    grd_List_View.SetRowCellValue(iRowHandle, "doc_date", sDOC_Date);
                    grd_List_View.SetRowCellValue(iRowHandle, "etd", sETD);
                    grd_List_View.SetRowCellValue(iRowHandle, "eta", sETA);

                    grd_List_View.SetRowCellValue(iRowHandle, "cs_pic_name", dr_1["FM_CS_NAME"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "w_dt", dr_1["W_DT"].ToString().Trim());

                    grd_List_View.SetRowCellValue(iRowHandle, "p_confirm", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "d_doc", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "d_sr", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "d_edi", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "e_etd", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "e_req", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "e_iss", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "e_tran", false);
                    grd_List_View.SetRowCellValue(iRowHandle, "e_prealert", false);

                    //=====
                    dr_2 = f_om_job_work.get_Job_Work(sBooking_No);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["P_CONFIRM"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "p_confirm", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "p_confirm", false);

                        if (dr_2["D_DOC"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "d_doc", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "d_doc", false);

                        if (dr_2["D_SR"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "d_sr", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "d_sr", false);

                        if (dr_2["D_EDI"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "d_edi", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "d_edi", false);

                        if (dr_2["E_ETD"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "e_etd", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "e_etd", false);

                        if (dr_2["E_REQ"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "e_req", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "e_req", false);

                        if (dr_2["E_ISS"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "e_iss", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "e_iss", false);

                        if (dr_2["E_TRAN"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "e_tran", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "e_tran", false);

                        if (dr_2["E_PREALERT"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "e_prealert", true);
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "e_prealert", false);
                    }
                    dr_2.Close();

                    //=====
                    pro_Bar.PerformStep();
                    Application.DoEvents();
                }
            }
            dr_1.Close();

            //=====
            grd_List_View.ClearSorting();

            if (rad_ETD.Checked == true)
            {
                grd_List_View.Columns["etd"].GroupIndex = -1;
                grd_List_View.Columns["pickup_date"].GroupIndex = -1;
                grd_List_View.Columns["doc_date"].GroupIndex = -1;
                grd_List_View.Columns["etd"].GroupIndex = 1;
                grd_List_View.Columns["etd"].Caption = "ETD ";
                grd_List_View.Columns["etd"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            }

            if (rad_Pickup_Date.Checked == true)
            {
                grd_List_View.Columns["etd"].GroupIndex = -1;
                grd_List_View.Columns["pickup_date"].GroupIndex = -1;
                grd_List_View.Columns["doc_date"].GroupIndex = -1;
                grd_List_View.Columns["pickup_date"].GroupIndex = 1;
                grd_List_View.Columns["pickup_date"].Caption = "Pickup Date ";
                grd_List_View.Columns["pickup_date"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            }

            if (rad_DOC_Date.Checked == true)
            {
                grd_List_View.Columns["etd"].GroupIndex = -1;
                grd_List_View.Columns["pickup_date"].GroupIndex = -1;
                grd_List_View.Columns["doc_date"].GroupIndex = -1;
                grd_List_View.Columns["doc_date"].GroupIndex = 1;
                grd_List_View.Columns["doc_date"].Caption = "Document Close Date ";
                grd_List_View.Columns["doc_date"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            }
            
            //=====
            pro_Bar.Visible = false;
            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = -1;

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data;

            //=====
            if (e.Column.FieldName == "p_confirm")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "p_confirm");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "d_doc")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "d_doc");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "d_sr")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "d_sr");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "d_edi")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "d_edi");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_etd")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "e_etd");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_req")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "e_req");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_iss")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "e_iss");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_tran")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "e_tran");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_prealert")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "e_prealert");
                if (sCHK_Data == "Checked")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sShip_Method, sShip_Type;

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                sBooking_No = grd_List_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                sShip_Method = grd_List_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_List_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    if (_frmBookingInput_SO == null) _frmBookingInput_SO = new frmBookingInput_SO();
                    if (_frmBookingInput_SO.IsDisposed == true) _frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput_SO = new frmBookingInput_SO();
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_SO.MdiParent = this.MdiParent;
                            _frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_SO.Show();
                            _frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_SO _frm = new frmBookingInput_SO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }                
                }
                else if (sShip_Method == "A" && sShip_Type == "O")
                {
                    if (_frmBookingInput_AO == null) _frmBookingInput_AO = new frmBookingInput_AO();
                    if (_frmBookingInput_AO.IsDisposed == true) _frmBookingInput_AO = new frmBookingInput_AO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput_AO = new frmBookingInput_AO();
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_AO.MdiParent = this.MdiParent;
                            _frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_AO.Show();
                            _frmBookingInput_AO.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                }
                else if (sShip_Method == "S" && sShip_Type == "I")
                {
                    if (_frmBookingInput_SI == null) _frmBookingInput_SI = new frmBookingInput_SI();
                    if (_frmBookingInput_SI.IsDisposed == true) _frmBookingInput_SI = new frmBookingInput_SI();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBookingInput_SI = new frmBookingInput_SI();
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput_SI.MdiParent = this.MdiParent;
                            _frmBookingInput_SI.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput_SI.Show();
                            _frmBookingInput_SI.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput_SI _frm = new frmBookingInput_SI();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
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
                            //=====
                            _frmBookingInput = new frmBookingInput();
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput.Show();
                            _frmBookingInput.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBookingInput.MdiParent = this.MdiParent;
                            _frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                            _frmBookingInput.Show();
                            _frmBookingInput.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        //=====
                        frmBookingInput _frm = new frmBookingInput();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
                    }
                    
                }

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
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

        
    }
}