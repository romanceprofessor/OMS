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

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmDashBoard_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        Point PanelMouseDownLocation;
        Point PanelMouseDownLocation_1;

        //=====
        DataTable _tbl_Pickup = new DataTable();
        DataTable _tbl_DOC = new DataTable();
        DataTable _tbl_ETD = new DataTable();
        DataTable dt_POPUP = new DataTable();

        public frmDashBoard_2()
        {
            //=====
            InitializeComponent();

            //=====
            grd_Pickup.DataSource = CreateTable_Pickup();
            grd_DOC.DataSource = CreateTable_DOC();
            grd_ETD.DataSource = CreateTable_ETD();
        }

        private DataTable CreateTable_Pickup()
        {
            //=====
            _tbl_Pickup.Columns.Add("booking_no", typeof(string));
            _tbl_Pickup.Columns.Add("ship_method", typeof(string));
            _tbl_Pickup.Columns.Add("ship_type", typeof(string));
            _tbl_Pickup.Columns.Add("shpr_name", typeof(string));
            _tbl_Pickup.Columns.Add("pickup_date", typeof(string));
            _tbl_Pickup.Columns.Add("doc_date", typeof(string));
            _tbl_Pickup.Columns.Add("pol", typeof(string));
            _tbl_Pickup.Columns.Add("pod", typeof(string));
            _tbl_Pickup.Columns.Add("etd", typeof(string));
            _tbl_Pickup.Columns.Add("eta", typeof(string));
            _tbl_Pickup.Columns.Add("p_confirm", typeof(Boolean));
            _tbl_Pickup.Columns.Add("c_confirm", typeof(string));
            

            return _tbl_Pickup;
        }

        private DataTable CreateTable_DOC()
        {
            //=====
            _tbl_DOC.Columns.Add("booking_no", typeof(string));
            _tbl_DOC.Columns.Add("ship_method", typeof(string));
            _tbl_DOC.Columns.Add("ship_type", typeof(string));
            _tbl_DOC.Columns.Add("shpr_name", typeof(string));
            _tbl_DOC.Columns.Add("pickup_date", typeof(string));
            _tbl_DOC.Columns.Add("doc_date", typeof(string));
            _tbl_DOC.Columns.Add("pol", typeof(string));
            _tbl_DOC.Columns.Add("pod", typeof(string));
            _tbl_DOC.Columns.Add("etd", typeof(string));
            _tbl_DOC.Columns.Add("eta", typeof(string));
            _tbl_DOC.Columns.Add("d_doc", typeof(Boolean));
            _tbl_DOC.Columns.Add("d_sr", typeof(Boolean));
            _tbl_DOC.Columns.Add("d_edi", typeof(Boolean));
            _tbl_DOC.Columns.Add("c_doc", typeof(string));
            _tbl_DOC.Columns.Add("c_sr", typeof(string));
            _tbl_DOC.Columns.Add("c_edi", typeof(string));

            return _tbl_DOC;
        }

        private DataTable CreateTable_ETD()
        {
            //=====
            _tbl_ETD.Columns.Add("booking_no", typeof(string));
            _tbl_ETD.Columns.Add("ship_method", typeof(string));
            _tbl_ETD.Columns.Add("ship_type", typeof(string));
            _tbl_ETD.Columns.Add("shpr_name", typeof(string));
            _tbl_ETD.Columns.Add("pickup_date", typeof(string));
            _tbl_ETD.Columns.Add("doc_date", typeof(string));
            _tbl_ETD.Columns.Add("pol", typeof(string));
            _tbl_ETD.Columns.Add("pod", typeof(string));
            _tbl_ETD.Columns.Add("etd", typeof(string));
            _tbl_ETD.Columns.Add("eta", typeof(string));
            _tbl_ETD.Columns.Add("e_etd", typeof(Boolean));
            _tbl_ETD.Columns.Add("e_req", typeof(Boolean));
            _tbl_ETD.Columns.Add("e_iss", typeof(Boolean));
            _tbl_ETD.Columns.Add("e_tran", typeof(Boolean));
            _tbl_ETD.Columns.Add("e_prealert", typeof(Boolean));
            _tbl_ETD.Columns.Add("c_etd", typeof(string));
            _tbl_ETD.Columns.Add("c_req", typeof(string));
            _tbl_ETD.Columns.Add("c_iss", typeof(string));
            _tbl_ETD.Columns.Add("c_tran", typeof(string));
            _tbl_ETD.Columns.Add("c_prealert", typeof(string));
            
            return _tbl_ETD;
        }

        private void dtm_ToDay_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }

        private void frmDashBoard_2_Load(object sender, EventArgs e)
        {
            //=====
            DateTime dValue;

            //=====
            dtm_ToDay.Text = Common.convert_8_DateTime(Common.comVarUserDate); Application.DoEvents();
            dValue = new DateTime(int.Parse(DateTime.Now.ToString("yyyy")), int.Parse(DateTime.Now.ToString("MM")), int.Parse(DateTime.Now.ToString("dd")));
            lbl_Week.Text = dValue.DayOfWeek.ToString();
            lbl_2_After_Day.Text = DateTime.Now.AddDays(-2).ToString("yyyyMMdd");

            pop_FM_CS.Text = Common.comVarUserID;
            pop_FM_CS_Leave(null, null);

            //=====
            cmd_Job_Search_Click(null, null);

            cmd_Memo_Search(null, null);
        }

        private void cmd_Job_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            cmd_Pickup_Search_Click(null, null); Application.DoEvents();
            cmd_DOC_Search_Click(null, null); Application.DoEvents();
            cmd_ETD_Search_Click(null, null); Application.DoEvents();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Pickup_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sToDay, sBooking_No, sPickup_Date, sDOC_Date, sETD, sETA;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_Pickup, _tbl_Pickup); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, pop_FM_CS.Text.Trim(), "PICKUP");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, pop_FM_CS.Text.Trim(), "PICKUP");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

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
                    grd_Pickup_View.AddNewRow();
                    iRowHandle = grd_Pickup_View.GetRowHandle(grd_Pickup_View.DataRowCount);

                    grd_Pickup_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString().Trim());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString().Trim());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "shpr_name", dr_1["CUST_NAME"].ToString());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "pickup_date", sPickup_Date);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "doc_date", sDOC_Date);

                    grd_Pickup_View.SetRowCellValue(iRowHandle, "pol", dr_1["POL_NAME"].ToString().Trim());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "pod", dr_1["POD_NAME"].ToString().Trim());

                    grd_Pickup_View.SetRowCellValue(iRowHandle, "etd", sETD);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "eta", sETA);

                    //=====
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "p_confirm", false);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, "c_confirm", "");

                    dr_2 = f_om_job_work.get_Job_Work(sBooking_No);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["P_CONFIRM"].ToString() == "Y")
                        {
                            grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["p_confirm"], true);
                            grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["c_confirm"], "Y");
                        }
                        else
                        {
                            grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["p_confirm"], false);
                            grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["c_confirm"], "");
                        }
                    }
                    dr_2.Close();
                }
            }
            dr_1.Close();
            grd_Pickup_View.RefreshData();
            grd_Pickup_View.FocusedRowHandle = -1;
        }

        private void cmd_DOC_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sToDay, sBooking_No, sPickup_Date, sDOC_Date, sETD, sETA;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_DOC, _tbl_DOC); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, pop_FM_CS.Text.Trim(), "DOCUMENT");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, pop_FM_CS.Text.Trim(), "DOCUMENT");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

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
                    grd_DOC_View.AddNewRow();
                    iRowHandle = grd_DOC_View.GetRowHandle(grd_DOC_View.DataRowCount);

                    grd_DOC_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString().Trim());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString().Trim());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "shpr_name", dr_1["CUST_NAME"].ToString());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "pickup_date", sPickup_Date);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "doc_date", sDOC_Date);

                    grd_DOC_View.SetRowCellValue(iRowHandle, "pol", dr_1["POL_NAME"].ToString().Trim());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "pod", dr_1["POD_NAME"].ToString().Trim());

                    grd_DOC_View.SetRowCellValue(iRowHandle, "etd", sETD);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "eta", sETA);

                    //=====
                    grd_DOC_View.SetRowCellValue(iRowHandle, "d_doc", false);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "d_sr", false);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "d_edi", false);

                    grd_DOC_View.SetRowCellValue(iRowHandle, "c_doc", "");
                    grd_DOC_View.SetRowCellValue(iRowHandle, "c_sr", "");
                    grd_DOC_View.SetRowCellValue(iRowHandle, "c_edi", "");

                    //=====
                    dr_2 = f_om_job_work.get_Job_Work(sBooking_No);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["D_DOC"].ToString() == "Y")
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_doc", true);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_doc", "Y");
                        }
                        else
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_doc", false);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_doc", "");
                        }

                        if (dr_2["D_SR"].ToString() == "Y")
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_sr", true);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_sr", "Y");
                        }
                        else
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_sr", false);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_sr", "");
                        }

                        if (dr_2["D_EDI"].ToString() == "Y")
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_edi", true);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_edi", "Y");
                        }
                        else
                        {
                            grd_DOC_View.SetRowCellValue(iRowHandle, "d_edi", false);
                            grd_DOC_View.SetRowCellValue(iRowHandle, "c_edi", "");
                        }
                    }
                    dr_2.Close();
                }
            }
            dr_1.Close();
            grd_DOC_View.RefreshData();
            grd_DOC_View.FocusedRowHandle = -1;
        }

        private void cmd_ETD_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sToDay, sBooking_No, sPickup_Date, sDOC_Date, sETD, sETA;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_ETD, _tbl_ETD); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, pop_FM_CS.Text.Trim(), "ETD");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, pop_FM_CS.Text.Trim(), "ETD");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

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
                    grd_ETD_View.AddNewRow();
                    iRowHandle = grd_ETD_View.GetRowHandle(grd_ETD_View.DataRowCount);

                    grd_ETD_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString().Trim());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString().Trim());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "shpr_name", dr_1["CUST_NAME"].ToString());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "pickup_date", sPickup_Date);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "doc_date", sDOC_Date);

                    grd_ETD_View.SetRowCellValue(iRowHandle, "pol", dr_1["POL_NAME"].ToString().Trim());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "pod", dr_1["POD_NAME"].ToString().Trim());

                    grd_ETD_View.SetRowCellValue(iRowHandle, "etd", sETD);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "eta", sETA);
                    
                    //=====
                    grd_ETD_View.SetRowCellValue(iRowHandle, "e_etd", false);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "e_req", false);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "e_iss", false);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "e_tran", false);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "e_prealert", false);

                    grd_ETD_View.SetRowCellValue(iRowHandle, "c_etd", "");
                    grd_ETD_View.SetRowCellValue(iRowHandle, "c_req", "");
                    grd_ETD_View.SetRowCellValue(iRowHandle, "c_iss", "");
                    grd_ETD_View.SetRowCellValue(iRowHandle, "c_tran", "");
                    grd_ETD_View.SetRowCellValue(iRowHandle, "c_prealert", "");

                    dr_2 = f_om_job_work.get_Job_Work(sBooking_No);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["E_ETD"].ToString() == "Y")
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_etd", true);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_etd", "Y");
                        }
                        else
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_etd", false);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_etd", "");
                        }

                        if (dr_2["E_REQ"].ToString() == "Y")
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_req", true);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_req", "Y");
                        }
                        else
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_req", false);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_req", "");
                        }

                        if (dr_2["E_ISS"].ToString() == "Y")
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_iss", true);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_iss", "Y");
                        }
                        else
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_iss", false);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_iss", "");
                        }

                        if (dr_2["E_TRAN"].ToString() == "Y")
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_tran", true);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_tran", "Y");
                        }
                        else
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_tran", false);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_tran", "");
                        }

                        if (dr_2["E_PREALERT"].ToString() == "Y")
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_prealert", true);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_prealert", "Y");
                        }
                        else
                        {
                            grd_ETD_View.SetRowCellValue(iRowHandle, "e_prealert", false);
                            grd_ETD_View.SetRowCellValue(iRowHandle, "c_prealert", "");
                        }
                    }
                    dr_2.Close();

                }
            }
            dr_1.Close();
            grd_ETD_View.RefreshData();
            grd_ETD_View.FocusedRowHandle = -1;
        }

        private void cmd_Job_Search_Click_1(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            cmd_Pickup_Search_Click(null, null); Application.DoEvents();
            cmd_DOC_Search_Click(null, null); Application.DoEvents();
            cmd_ETD_Search_Click(null, null); Application.DoEvents();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void grd_Pickup_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sShip_Method, sShip_Type;

            //=====
            iRowHandle = grd_Pickup_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                sBooking_No = grd_Pickup_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                sShip_Method = grd_Pickup_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_Pickup_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    //=====
                    if (frmMain._frmBookingInput_SO == null) frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                    if (frmMain._frmBookingInput_SO.IsDisposed == true) frmMain._frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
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
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        if (frmMain._frmBookingInput_AO == null) frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                        if (frmMain._frmBookingInput_AO.IsDisposed == true) frmMain._frmBookingInput_AO = new frmBookingInput_AO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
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
                    else
                    {
                        //=====
                        if (frmMain._frmBookingInput == null) frmMain._frmBookingInput = new frmBookingInput();
                        if (frmMain._frmBookingInput.IsDisposed == true) frmMain._frmBookingInput = new frmBookingInput();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput = new frmBookingInput();
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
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
                }

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void grd_DOC_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sShip_Method, sShip_Type;

            //=====
            iRowHandle = grd_DOC_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                sBooking_No = grd_DOC_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                sShip_Method = grd_DOC_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_DOC_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    //=====
                    if (frmMain._frmBookingInput_SO == null) frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                    if (frmMain._frmBookingInput_SO.IsDisposed == true) frmMain._frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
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
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        if (frmMain._frmBookingInput_AO == null) frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                        if (frmMain._frmBookingInput_AO.IsDisposed == true) frmMain._frmBookingInput_AO = new frmBookingInput_AO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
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
                    else
                    {
                        //=====
                        if (frmMain._frmBookingInput == null) frmMain._frmBookingInput = new frmBookingInput();
                        if (frmMain._frmBookingInput.IsDisposed == true) frmMain._frmBookingInput = new frmBookingInput();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput = new frmBookingInput();
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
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
                }

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void cmd_Job_Save_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sYN, sResult, sDoc_YN, sSR_YN, sEDI_YN, sETD_YN, sReq_YN, sIss_YN, sTran_YN, sPre_YN;

            //=====
            SqlDataReader dr_1;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //===============================
            //===== Pickup Check Data 저장
            for (int i = 0; i <= grd_Pickup_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_Pickup_View.GetRowHandle(i);

                sBooking_No = grd_Pickup_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();

                sYN = grd_Pickup_View.GetRowCellValue(iRowHandle, "p_confirm").ToString();
                if (sYN == "True")
                    sYN = "Y";
                else
                    sYN = "";

                //===== 
                dr_1 = f_om_job_work.get_Job_Work(sBooking_No);
                if (dr_1.HasRows)
                {
                    //===== Update
                    sResult = f_om_job_work.update_Job_Work_Pickup(sBooking_No, sYN);
                }
                else
                {
                    //===== Insert
                    sResult = f_om_job_work.save_Job_Work_Pickup(sBooking_No, sYN);
                }
                dr_1.Close();

                //===== 트럭관련 Job Process Update
                dr_1 = f_om_booking.get_Booking_1(sBooking_No);
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    if (sYN == "") sYN = "N";
                    sResult = f_om_job_check.update_Job_Check_Truck_ACT(sBooking_No, dr_1["TRUCK_NAME"].ToString().Trim(), sYN);
                }
                dr_1.Close();

            }
            grd_Pickup_View.RefreshData();
            grd_Pickup_View.FocusedRowHandle = -1;

            //===============================
            //===== Document 이후 Job Work
            for (int i = 0; i <= grd_DOC_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_DOC_View.GetRowHandle(i);

                sBooking_No = grd_DOC_View.GetRowCellValue(iRowHandle, "booking_no").ToString();

                sDoc_YN = grd_DOC_View.GetRowCellValue(iRowHandle, "d_doc").ToString(); if (sDoc_YN == "True") sDoc_YN = "Y"; else sDoc_YN = "";
                sSR_YN = grd_DOC_View.GetRowCellValue(iRowHandle, "d_sr").ToString(); if (sSR_YN == "True") sSR_YN = "Y"; else sSR_YN = "";
                sEDI_YN = grd_DOC_View.GetRowCellValue(iRowHandle, "d_edi").ToString(); if (sEDI_YN == "True") sEDI_YN = "Y"; else sEDI_YN = "";

                //===== 
                dr_1 = f_om_job_work.get_Job_Work(sBooking_No);
                if (dr_1.HasRows)
                {
                    //===== Update
                    sResult = f_om_job_work.update_Job_Work_Document(sBooking_No, sDoc_YN, sSR_YN, sEDI_YN);
                }
                else
                {
                    //===== Insert
                    sResult = f_om_job_work.save_Job_Work_Document(sBooking_No, sDoc_YN, sSR_YN, sEDI_YN);
                }
                dr_1.Close();

                //===== 서류관련 Job Process Update
                dr_1 = f_om_booking.get_Booking_1(sBooking_No);
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    if (sDoc_YN == "") sDoc_YN = "N";
                    sResult = f_om_job_check.update_Job_Check_Customs_ACT(sBooking_No, dr_1["CLEARANCE_NAME"].ToString().Trim(), sDoc_YN);
                }
                dr_1.Close();

            }
            grd_DOC_View.RefreshData();
            grd_DOC_View.FocusedRowHandle = -1;

            //===============================
            //===== 출항 이후 Job Work
            for (int i = 0; i <= grd_ETD_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_ETD_View.GetRowHandle(i);

                sBooking_No = grd_ETD_View.GetRowCellValue(iRowHandle, "booking_no").ToString();

                sETD_YN = grd_ETD_View.GetRowCellValue(iRowHandle, "e_etd").ToString(); if (sETD_YN == "True") sETD_YN = "Y"; else sETD_YN = "";
                sReq_YN = grd_ETD_View.GetRowCellValue(iRowHandle, "e_req").ToString(); if (sReq_YN == "True") sReq_YN = "Y"; else sReq_YN = "";
                sIss_YN = grd_ETD_View.GetRowCellValue(iRowHandle, "e_iss").ToString(); if (sIss_YN == "True") sIss_YN = "Y"; else sIss_YN = "";
                sTran_YN = grd_ETD_View.GetRowCellValue(iRowHandle, "e_tran").ToString(); if (sTran_YN == "True") sTran_YN = "Y"; else sTran_YN = "";
                sPre_YN = grd_ETD_View.GetRowCellValue(iRowHandle, "e_prealert").ToString(); if (sPre_YN == "True") sPre_YN = "Y"; else sPre_YN = "";

                //===== 
                dr_1 = f_om_job_work.get_Job_Work(sBooking_No);
                if (dr_1.HasRows)
                {
                    //===== Update
                    sResult = f_om_job_work.update_Job_Work_ETD(sBooking_No, sETD_YN, sReq_YN, sIss_YN, sTran_YN, sPre_YN);
                }
                else
                {
                    //===== Insert
                    sResult = f_om_job_work.save_Job_Work_ETD(sBooking_No, sETD_YN, sReq_YN, sIss_YN, sTran_YN, sPre_YN);
                }
                dr_1.Close();

                //===== Pre-Alert 관련 Job Process Update
                sResult = f_om_job_check.update_Job_Check_Mail_1_ACT(sBooking_No, sPre_YN);

                //===== 보험 관련 Job Process Update
                dr_1 = f_om_booking.get_Booking_1(sBooking_No);
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    if (sETD_YN == "") sETD_YN = "N";
                    sResult = f_om_job_check.update_Job_Check_Insurance_ACT(sBooking_No, dr_1["INSURANCE_NAME"].ToString().Trim(), sETD_YN);
                }
                dr_1.Close();
            }
            grd_ETD_View.RefreshData();
            grd_ETD_View.FocusedRowHandle = -1;

            //=====
            cmd_Job_Search_Click(null, null);
        }

        private void dtm_ToDay_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_ToDay.Text.Replace("-", "").Replace("_", "") != "")
            {
                lbl_Week.Text = dtm_ToDay.DateTime.DayOfWeek.ToString();
                lbl_2_After_Day.Text = dtm_ToDay.DateTime.AddDays(-2).ToString("yyyyMMdd");
            }
        }

        private void grd_ETD_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sShip_Method, sShip_Type;

            //=====
            iRowHandle = grd_ETD_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                sBooking_No = grd_ETD_View.GetRowCellValue(iRowHandle, "booking_no").ToString().Trim();
                sShip_Method = grd_ETD_View.GetRowCellValue(iRowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_ETD_View.GetRowCellValue(iRowHandle, "ship_type").ToString();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    //=====
                    if (frmMain._frmBookingInput_SO == null) frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                    if (frmMain._frmBookingInput_SO.IsDisposed == true) frmMain._frmBookingInput_SO = new frmBookingInput_SO();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmMain._frmBookingInput_SO.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            frmMain._frmBookingInput_SO = new frmBookingInput_SO();
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                            frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sBooking_No;
                            frmMain._frmBookingInput_SO.Show();
                            frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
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
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        if (frmMain._frmBookingInput_AO == null) frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                        if (frmMain._frmBookingInput_AO.IsDisposed == true) frmMain._frmBookingInput_AO = new frmBookingInput_AO();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_AO.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_AO = new frmBookingInput_AO();
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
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
                    else
                    {
                        //=====
                        if (frmMain._frmBookingInput == null) frmMain._frmBookingInput = new frmBookingInput();
                        if (frmMain._frmBookingInput.IsDisposed == true) frmMain._frmBookingInput = new frmBookingInput();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput = new frmBookingInput();
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sBooking_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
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
                }

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "") { txt_FM_CS_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_CS.Text = "";
                txt_FM_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_FM_CS_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_JobProcess();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
                                           string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");


                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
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
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        public void cmd_Memo_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo, sResult;

            sLocation_X = pnl_Memo.Location.X.ToString();
            sLocation_Y = pnl_Memo.Location.Y.ToString();
            sSize_W = pnl_Memo.Size.Width.ToString();
            sSize_H = pnl_Memo.Size.Height.ToString();

            //=====
            SqlDataReader dr_1;

            dr_1 = f_om_memo.get_Memo_Data();
            if (dr_1.HasRows)
            {
                sResult = f_om_memo.Update_Memo(sLocation_X, sLocation_Y, sSize_W, sSize_H, memo_Data.Text);
            }
            else
            {
                sResult = f_om_memo.Insert_Memo(sLocation_X, sLocation_Y, sSize_W, sSize_H, memo_Data.Text);
                
            }
            dr_1.Close();
        }        

        private void cmd_Memo_Search(object sender, EventArgs e)
        {
            //=====
            string sLocation_X, sLocation_Y, sSize_W, sSize_H, sMemo;


            //=====
            SqlDataReader dr_1;

            dr_1 = f_om_memo.get_Memo_Data();
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sLocation_X = dr_1["location_x"].ToString().Trim();
                sLocation_Y = dr_1["location_y"].ToString().Trim();
                sSize_W = dr_1["size_w"].ToString().Trim();
                sSize_H = dr_1["size_h"].ToString().Trim();

                pnl_Memo.Location = new Point(int.Parse(sLocation_X), int.Parse(sLocation_Y));
                //pnl_Memo.Size = new Size (int.Parse(sSize_W),int.Parse(sSize_H));
                
                sMemo = dr_1["memo"].ToString().Trim();
                memo_Data.Text = sMemo;
            }           
            dr_1.Close();

           
        }

        private void pnl_Note_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Note_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Memo.Left += e.X - PanelMouseDownLocation.X;
                pnl_Memo.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void memo_Data_Leave(object sender, EventArgs e)
        {
            cmd_Memo_Save_Click(null, null);
        }


    }
}