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
    public partial class frmDashBoard_1 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl_4 = new DataTable();
        DataTable _tbl_7 = new DataTable();
        DataTable _tbl_Pickup = new DataTable();
        DataTable _tbl_DOC = new DataTable();
        DataTable _tbl_ETD = new DataTable();
        DataTable _tbl_Booking = new DataTable();

        public static frmBooking_Unused _frmBooking_Unused = null;

        public frmDashBoard_1()
        {
            //=====
            InitializeComponent();

            //=====
            gridControl4.DataSource = CreateTable_4();
            gridControl7.DataSource = CreateTable_7();
            grd_Pickup.DataSource = CreateTable_Pickup();
            grd_DOC.DataSource = CreateTable_DOC();
            grd_ETD.DataSource = CreateTable_ETD();
            grd_List.DataSource = CreateTable_Booking();
        }

        private DataTable CreateTable_4()
        {
            //=====
            _tbl_4.Columns.Add("C1", typeof(string));
            _tbl_4.Columns.Add("C2", typeof(int));
            _tbl_4.Columns.Add("C3", typeof(string));

            return _tbl_4;
        }

        private DataTable CreateTable_7()
        {
            //=====
            _tbl_7.Columns.Add("C1", typeof(string));
            _tbl_7.Columns.Add("C2", typeof(int));

            return _tbl_7;
        }

        private DataTable CreateTable_Booking()
        {
            //=====
            _tbl_Booking.Columns.Add("C1", typeof(string));
            _tbl_Booking.Columns.Add("C2", typeof(int));
            _tbl_Booking.Columns.Add("C3", typeof(string));

            return _tbl_4;
        }

        private DataTable CreateTable_Pickup()
        {
            //=====
            _tbl_Pickup.Columns.Add("booking_no", typeof(string));
            _tbl_Pickup.Columns.Add("shpr_name", typeof(string));
            _tbl_Pickup.Columns.Add("p_confirm", typeof(Boolean));
            _tbl_Pickup.Columns.Add("c_confirm", typeof(string));
            _tbl_Pickup.Columns.Add("ship_method", typeof(string));
            _tbl_Pickup.Columns.Add("ship_type", typeof(string));

            return _tbl_Pickup;
        }

        private DataTable CreateTable_DOC()
        {
            //=====
            _tbl_DOC.Columns.Add("booking_no", typeof(string));
            _tbl_DOC.Columns.Add("shpr_name", typeof(string));
            _tbl_DOC.Columns.Add("d_doc", typeof(Boolean));
            _tbl_DOC.Columns.Add("d_sr", typeof(Boolean));
            _tbl_DOC.Columns.Add("d_edi", typeof(Boolean));
            _tbl_DOC.Columns.Add("c_doc", typeof(string));
            _tbl_DOC.Columns.Add("c_sr", typeof(string));
            _tbl_DOC.Columns.Add("c_edi", typeof(string));
            _tbl_DOC.Columns.Add("ship_method", typeof(string));
            _tbl_DOC.Columns.Add("ship_type", typeof(string));

            return _tbl_DOC;
        }

        private DataTable CreateTable_ETD()
        {
            //=====
            _tbl_ETD.Columns.Add("booking_no", typeof(string));
            _tbl_ETD.Columns.Add("shpr_name", typeof(string));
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
            _tbl_ETD.Columns.Add("ship_method", typeof(string));
            _tbl_ETD.Columns.Add("ship_type", typeof(string));

            return _tbl_ETD;
        }

        private void frmDashBoard_1_Load(object sender, EventArgs e)
        {
            //=====
            DateTime dValue;

            //=====
            dtm_Date1.Text = DateTime.Now.ToString("yyyy-MM");

            //=====
            dtm_ToDay.Text = Common.comVarUserDate; Application.DoEvents();
            dValue = new DateTime(int.Parse(DateTime.Now.ToString("yyyy")), int.Parse(DateTime.Now.ToString("MM")), int.Parse(DateTime.Now.ToString("dd")));
            lbl_Week.Text = dValue.DayOfWeek.ToString();
            lbl_2_After_Day.Text = DateTime.Now.AddDays(-2).ToString("yyyyMMdd");

            //=====
            cmd_Search_Click(null, null);
            //cmd_Job_Search_Click(null, null);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            simpleButton4_Click(null, null); Application.DoEvents();
            simpleButton7_Click(null, null); Application.DoEvents();
            cmd_Booking_Unused_Click(null, null); Application.DoEvents();
        }

        private void simpleButton7_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            SqlDataReader dr_1;

            //=====
            _tbl_7.Clear(); Application.DoEvents();
            gridControl7.DataSource = _tbl_7; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN OUTBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "Ocean Outbound");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], int.Parse(dr_1[0].ToString()));

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN INBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "Ocean Inbound");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], int.Parse(dr_1[0].ToString()));

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN TRIANGLE", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "Ocean triangle");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], int.Parse(dr_1[0].ToString()));

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("AIR OUTBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "Air Outbound");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], int.Parse(dr_1[0].ToString()));

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("AIR INBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "Air Inbound");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], int.Parse(dr_1[0].ToString()));

            }
            dr_1.Close();
            gridView7.AddNewRow();
            gridView7.RefreshData();
            Application.DoEvents();

            //=====
        }

        private void simpleButton4_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            SqlDataReader dr_1;

            //=====
            _tbl_4.Clear(); Application.DoEvents();
            gridControl4.DataSource = _tbl_4; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("최초입력", dtm_Date1.Text.Replace("-", ""));
            //dr_1 = f_om_booking.get_Booking_GROUP_Count("CS COUNT", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView4.AddNewRow();

                    iRowHandle = gridView4.GetRowHandle(gridView4.DataRowCount);

                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C1"], sUser_ID);
                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C3"], sUser_KName);
                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C2"], int.Parse(dr_1[1].ToString()));
                }
            }
            dr_1.Close();
            gridView4.RefreshData();
        }

        private void cmd_ETD_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sToDay, sBooking_No;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_ETD, _tbl_ETD); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, Common.comVarUserID, "ETD");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, Common.comVarUserID, "ETD");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //=====
                    grd_ETD_View.AddNewRow();
                    iRowHandle = grd_ETD_View.GetRowHandle(grd_ETD_View.DataRowCount);

                    grd_ETD_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_ETD_View.SetRowCellValue(iRowHandle, "shpr_name", dr_1["CUST_NAME"].ToString());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString());
                    grd_ETD_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString());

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

        private void cmd_Pickup_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sToDay, sBooking_No;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_Pickup, _tbl_Pickup); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, Common.comVarUserID, "PICKUP");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, Common.comVarUserID, "PICKUP");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //=====
                    grd_Pickup_View.AddNewRow();
                    iRowHandle = grd_Pickup_View.GetRowHandle(grd_Pickup_View.DataRowCount);

                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["booking_no"], sBooking_No);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["shpr_name"], dr_1["CUST_NAME"].ToString());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["ship_method"], dr_1["SHIP_METHOD"].ToString());
                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["ship_type"], dr_1["SHIP_TYPE"].ToString());

                    //=====
                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["p_confirm"], false);
                    grd_Pickup_View.SetRowCellValue(iRowHandle, grd_Pickup_View.Columns["c_confirm"], "");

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
            string sToDay, sBooking_No;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Common.grid_Clear(grd_DOC, _tbl_DOC); Application.DoEvents();

            //=====
            sToDay = dtm_ToDay.Text.Replace("-", "").Replace("_", "");

            //=====
            if (lbl_Week.Text == "Monday")
                dr_1 = f_om_booking.get_Booking_2(lbl_2_After_Day.Text, sToDay, Common.comVarUserID, "DOCUMENT");
            else
                dr_1 = f_om_booking.get_Booking_2(sToDay, Common.comVarUserID, "DOCUMENT");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sBooking_No = dr_1["B_REF_NO"].ToString();

                    //=====
                    grd_DOC_View.AddNewRow();
                    iRowHandle = grd_DOC_View.GetRowHandle(grd_DOC_View.DataRowCount);

                    grd_DOC_View.SetRowCellValue(iRowHandle, "booking_no", sBooking_No);
                    grd_DOC_View.SetRowCellValue(iRowHandle, "shpr_name", dr_1["CUST_NAME"].ToString());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "ship_method", dr_1["SHIP_METHOD"].ToString());
                    grd_DOC_View.SetRowCellValue(iRowHandle, "ship_type", dr_1["SHIP_TYPE"].ToString());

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

        private void dtm_ToDay_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            if (dtm_ToDay.Text.Replace("-", "").Replace("_", "") != "")
            {
                lbl_Week.Text = dtm_ToDay.DateTime.DayOfWeek.ToString();
                lbl_2_After_Day.Text = dtm_ToDay.DateTime.AddDays(-2).ToString("yyyyMMdd");

                //=====
                cmd_Job_Search_Click(null, null);
            }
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

        private void dtm_ToDay_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_ToDay.Text.Replace("-", "").Replace("_", "") != "")
            {
                lbl_Week.Text = dtm_ToDay.DateTime.DayOfWeek.ToString();
                lbl_2_After_Day.Text = dtm_ToDay.DateTime.AddDays(-2).ToString("yyyyMMdd");
            }
        }

        private void cmd_Job_Save_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sBooking_No, sYN, sResult, sDoc_YN, sSR_YN, sEDI_YN, sETD_YN, sReq_YN, sIss_YN, sTran_YN, sPre_YN;

            //=====
            SqlDataReader dr_1;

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

        private void grd_Pickup_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data;

            //=====
            if (e.Column.FieldName == "p_confirm")
             {
                 sCHK_Data = grd_Pickup_View.GetRowCellDisplayText(e.RowHandle, "c_confirm");
                 if (sCHK_Data == "Y")
                 {
                     e.Appearance.BackColor = Color.DarkOrange;
                 }
             }
        }

        private void grd_DOC_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data;

            //=====
            if (e.Column.FieldName == "d_doc")
            {
                sCHK_Data = grd_DOC_View.GetRowCellDisplayText(e.RowHandle, "c_doc");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "d_sr")
            {
                sCHK_Data = grd_DOC_View.GetRowCellDisplayText(e.RowHandle, "c_sr");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "d_edi")
            {
                sCHK_Data = grd_DOC_View.GetRowCellDisplayText(e.RowHandle, "c_edi");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }
        }

        private void grd_ETD_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data;

            //=====
            if (e.Column.FieldName == "e_etd")
            {
                sCHK_Data = grd_ETD_View.GetRowCellDisplayText(e.RowHandle, "c_etd");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_req")
            {
                sCHK_Data = grd_ETD_View.GetRowCellDisplayText(e.RowHandle, "c_req");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_iss")
            {
                sCHK_Data = grd_ETD_View.GetRowCellDisplayText(e.RowHandle, "c_iss");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_tran")
            {
                sCHK_Data = grd_ETD_View.GetRowCellDisplayText(e.RowHandle, "c_tran");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

            if (e.Column.FieldName == "e_prealert")
            {
                sCHK_Data = grd_ETD_View.GetRowCellDisplayText(e.RowHandle, "c_prealert");
                if (sCHK_Data == "Y")
                {
                    e.Appearance.BackColor = Color.DarkOrange;
                }
            }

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
                    frmBookingInput_SO _frm = new frmBookingInput_SO();
                    _frm.MdiParent = this.MdiParent;
                    _frm.txt_B_REF_No.Text = sBooking_No;
                    _frm.Show();
                    _frm.cmd_Search_Click(null, null);
                }
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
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
                    frmBookingInput_SO _frm = new frmBookingInput_SO();
                    _frm.MdiParent = this.MdiParent;
                    _frm.txt_B_REF_No.Text = sBooking_No;
                    _frm.Show();
                    _frm.cmd_Search_Click(null, null);
                }
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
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
                    frmBookingInput_SO _frm = new frmBookingInput_SO();
                    _frm.MdiParent = this.MdiParent;
                    _frm.txt_B_REF_No.Text = sBooking_No;
                    _frm.Show();
                    _frm.cmd_Search_Click(null, null);
                }
                else
                {
                    if (sShip_Method == "A" && sShip_Type == "O")
                    {
                        //=====
                        frmBookingInput_AO _frm = new frmBookingInput_AO();
                        _frm.MdiParent = this.MdiParent;
                        _frm.txt_B_REF_No.Text = sBooking_No;
                        _frm.Show();
                        _frm.cmd_Search_Click(null, null);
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

        private void dtm_Date1_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_Booking_Unused_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            SqlDataReader dr_1;

            //=====
            _tbl_Booking.Clear(); Application.DoEvents();
            grd_List.DataSource = _tbl_Booking; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_Unused_Count();
            //dr_1 = f_om_booking.get_Booking_GROUP_Count("CS COUNT", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    grd_List_View.AddNewRow();

                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["C1"], sUser_ID);
                    grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["C3"], sUser_KName);
                    grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["C2"], int.Parse(dr_1[1].ToString()));
                }
            }
            dr_1.Close();
            grd_List_View.RefreshData();
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sUser_ID = null;
            string sShip_Method = "", sShip_Type = "", sField_Name;

            int iRowHandle;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                //=====              
                sUser_ID = grd_List_View.GetRowCellValue(iRowHandle, "C1").ToString();

                if (sField_Name == "C1" || sField_Name == "C2" || sField_Name == "C3")
                {

                    //===== Multi Window
                    if (_frmBooking_Unused == null) _frmBooking_Unused = new frmBooking_Unused();
                    if (_frmBooking_Unused.IsDisposed == true) _frmBooking_Unused = new frmBooking_Unused();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmBooking_Unused.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmBooking_Unused = new frmBooking_Unused();
                            _frmBooking_Unused.MdiParent = this.MdiParent;
                            _frmBooking_Unused.Show();                          
                            _frmBooking_Unused.dtm_Date1.Text = "2020-01-01";
                            _frmBooking_Unused.dtm_Date2.Text = DateTime.Today.ToString("yyyy-MM-dd");
                            _frmBooking_Unused.cbo_SA_type.Text = "ALL";
                            _frmBooking_Unused.cbo_io_type.Text = "ALL";
                            _frmBooking_Unused.pop_FM_CS.Text = sUser_ID;
                            _frmBooking_Unused.pop_FM_CS_Leave(null, null);
                            _frmBooking_Unused.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            _frmBooking_Unused.MdiParent = this.MdiParent;
                            _frmBooking_Unused.Show();
                            _frmBooking_Unused.dtm_Date1.Text = "2020-01-01";
                            _frmBooking_Unused.dtm_Date2.Text = DateTime.Today.ToString("yyyy-MM-dd");
                            _frmBooking_Unused.cbo_SA_type.Text = "ALL";
                            _frmBooking_Unused.cbo_io_type.Text = "ALL";
                            _frmBooking_Unused.pop_FM_CS.Text = sUser_ID;
                            _frmBooking_Unused.pop_FM_CS_Leave(null, null);
                            _frmBooking_Unused.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmBooking_Unused frm = new frmBooking_Unused();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.dtm_Date1.Text = "2020-01-01";
                        frm.dtm_Date2.Text = DateTime.Today.ToString("yyyy-MM-dd");
                        frm.cbo_SA_type.Text = "ALL";
                        frm.cbo_io_type.Text = "ALL";
                        frm.pop_FM_CS.Text = sUser_ID;
                        frm.pop_FM_CS_Leave(null, null);
                        frm.cmd_Search_Click(null, null);
                    }
                }
            }
        }

        

        
    }
}