using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;
using DevExpress.XtraCharts;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.Form;
using OMS.Form;

namespace OMS.Form
{
    public partial class frmTruck_Statistic : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable _tbl2 = new DataTable();

        public static frmTruck_Web_Status _frmTruck_Web_Status = null;
        public static frmTruck_Status _frmTruck_Status = null;

        
        public frmTruck_Statistic()
        {
            InitializeComponent();

            //===== 초기화
            CreateTable();
            CreateTable2();
        }

        private DataTable CreateTable()
        {

            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("truck_id", typeof(string));
            _tbl.Columns.Add("truck_name", typeof(string));
            _tbl.Columns.Add("reg_count", typeof(string));
            _tbl.Columns.Add("job_count", typeof(string));
            _tbl.Columns.Add("no_tracing_count", typeof(string));
            _tbl.Columns.Add("no_pickup_date_count", typeof(string));
            _tbl.Columns.Add("no_pickup_time_count", typeof(string));
            _tbl.Columns.Add("no_down_date_count", typeof(string));
            _tbl.Columns.Add("no_down_time_count", typeof(string));
            _tbl.Columns.Add("detail_view", typeof(string));
            
            
            return _tbl;
        }

        private DataTable CreateTable2()
        {

            //=====
            _tbl2.Columns.Add("seq", typeof(string));
            _tbl2.Columns.Add("truck_id", typeof(string));
            _tbl2.Columns.Add("truck_name", typeof(string));
            _tbl2.Columns.Add("reg_count", typeof(string));
            _tbl2.Columns.Add("job_count", typeof(string));
            _tbl2.Columns.Add("order_reg_count", typeof(string));
            _tbl2.Columns.Add("order_reg_complete_count", typeof(string));
            _tbl2.Columns.Add("pickup_plan_count", typeof(string));
            _tbl2.Columns.Add("pickup_actual_count", typeof(string));
            _tbl2.Columns.Add("down_plan_count", typeof(string));
            _tbl2.Columns.Add("down_actual_count", typeof(string));
            _tbl2.Columns.Add("order_cancel_count", typeof(string));
            _tbl2.Columns.Add("order_cancel_complete_count", typeof(string));
            _tbl2.Columns.Add("detail_view", typeof(string));
            
            return _tbl2;
        }

        private void frmTruck_Statistic_Load(object sender, EventArgs e)
        {
            dtm_Date1.Text = DateTime.Today.AddDays(-30).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Today.AddDays(-1).ToString("yyyy-MM-dd");
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            _tbl2.Clear(); Application.DoEvents();
            grd_List_EDI.DataSource = null; Application.DoEvents();

            Truck_Statistic_Web();

            Truck_Statistic_EDI();            
        }

        private void Truck_Statistic_Web()
        {
            string sDate1, sDate2;
            string sCompany_ID, sCompany_Name, sB_Ref_No;
            string sTruck_pickup_actual_day, sTruck_pickup_actual_time, sTruck_arrival_actual_day, sTruck_arrival_actual_time;
            int iPickup_Date_count = 0, iPickup_Time_Count = 0, iDown_Date_Count = 0, iDown_Time_Count = 0;
            int iSeq = 0, iReg_Count, iJob_Count, iNo_tracing_count;

            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            SqlDataReader dr_1, dr_2, dr_3;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            dr_1 = f_web_truck_company.get_Web_Truck_Company();
            if (dr_1.HasRows)
            {

                while (dr_1.Read())
                {
                    iSeq++;

                    sCompany_ID = dr_1["company_id"].ToString().Trim();
                    sCompany_Name = dr_1["company_name"].ToString().Trim();

                    iReg_Count = 0;
                    iJob_Count = 0;
                    iNo_tracing_count = 0;
                    iPickup_Date_count = 0;
                    iPickup_Time_Count = 0;
                    iDown_Date_Count = 0;
                    iDown_Time_Count = 0;

                    dr_2 = f_om_booking.get_Booking_Web_Truck_Status_Order_NoCheck(sDate1, sDate2, sCompany_ID);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            iReg_Count++; //===== OMS 등록 건수
                            sB_Ref_No = dr_2["b_ref_no"].ToString().Trim();
                            if (dr_2["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim() != "")
                            {
                                iJob_Count++; //===== 오더 메일 발송 건수

                                dr_3 = f_web_truck_trans_info.get_Truck_Trans(sB_Ref_No);
                                if (dr_3.HasRows)
                                {
                                    while (dr_3.Read())
                                    {
                                        if (dr_3["truck_pickup_actual_tm"].ToString().Trim().Length == 12)
                                        {
                                            sTruck_pickup_actual_day = dr_3["truck_pickup_actual_tm"].ToString().Trim().Substring(0, 8);
                                            sTruck_pickup_actual_day = Common.convert_8_DateTime(sTruck_pickup_actual_day);
                                            sTruck_pickup_actual_time = dr_3["truck_pickup_actual_tm"].ToString().Trim().Substring(8, 4);
                                            sTruck_pickup_actual_time = Common.convert_4_Time(sTruck_pickup_actual_time);
                                        }
                                        else if (dr_3["truck_pickup_actual_tm"].ToString().Trim().Length == 8)
                                        {

                                            sTruck_pickup_actual_day = dr_3["truck_pickup_actual_tm"].ToString().Trim().Substring(0, 8);
                                            sTruck_pickup_actual_day = Common.convert_8_DateTime(sTruck_pickup_actual_day);
                                            sTruck_pickup_actual_time = "";
                                        }
                                        else
                                        {
                                            sTruck_pickup_actual_day = "";
                                            sTruck_pickup_actual_time = "";
                                        }

                                        if (dr_3["truck_arrival_actual_tm"].ToString().Trim().Length == 12)
                                        {
                                            sTruck_arrival_actual_day = dr_3["truck_arrival_actual_tm"].ToString().Trim().Substring(0, 8);
                                            sTruck_arrival_actual_day = Common.convert_8_DateTime(sTruck_arrival_actual_day);
                                            sTruck_arrival_actual_time = dr_3["truck_arrival_actual_tm"].ToString().Trim().Substring(8, 4);
                                            sTruck_arrival_actual_time = Common.convert_4_Time(sTruck_arrival_actual_time);
                                        }
                                        else if (dr_3["truck_arrival_actual_tm"].ToString().Trim().Length == 8)
                                        {
                                            sTruck_arrival_actual_day = dr_3["truck_arrival_actual_tm"].ToString().Trim().Substring(0, 8);
                                            sTruck_arrival_actual_day = Common.convert_8_DateTime(sTruck_arrival_actual_day);
                                            sTruck_arrival_actual_time = "";
                                        }
                                        else
                                        {
                                            sTruck_arrival_actual_day = "";
                                            sTruck_arrival_actual_time = "";
                                        }

                                        if (sTruck_pickup_actual_day == "")
                                            iPickup_Date_count++;

                                        if (sTruck_pickup_actual_time == "")
                                            iPickup_Time_Count++;

                                        if (sTruck_arrival_actual_day == "")
                                            iDown_Date_Count++;

                                        if (sTruck_arrival_actual_time == "")
                                            iDown_Time_Count++;
                                    }
                                }
                                else
                                {
                                    iNo_tracing_count++;
                                }
                                dr_3.Close();

                            }//===== Order Mail 발송 건
                        }
                    }
                    dr_2.Close();

                    display_Grid_DataSet(iSeq.ToString(), sCompany_ID, sCompany_Name, iReg_Count, iJob_Count, iNo_tracing_count, iPickup_Date_count, iPickup_Time_Count, iDown_Date_Count, iDown_Time_Count);
                }
            }
            dr_1.Close();

            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();


            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Grid_DataSet(string sArg_Seq, string sArg_Company_ID, string sArg_Company_Name, int iArg_Reg_Count, int iArg_Job_Count, int iArg_No_Tracing_Count, int iArg_No_Pickup_Date_Count, int iArg_No_Pickup_Date_Time_Count, int iArg_No_Down_Date_Count, int iArg_No_Down_Time_Count)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
            dt_row["seq"] = sArg_Seq;
            dt_row["truck_id"] = sArg_Company_ID;
            dt_row["truck_name"] = sArg_Company_Name;
            dt_row["reg_count"] = iArg_Reg_Count.ToString();
            dt_row["job_count"] = iArg_Job_Count.ToString();
            dt_row["no_tracing_count"] = iArg_No_Tracing_Count.ToString();
            dt_row["no_pickup_date_count"] = iArg_No_Pickup_Date_Count.ToString();
            dt_row["no_pickup_time_count"] = iArg_No_Pickup_Date_Time_Count.ToString();
            dt_row["no_down_date_count"] = iArg_No_Down_Date_Count.ToString();
            dt_row["no_down_time_count"] = iArg_No_Down_Time_Count.ToString();
            dt_row["detail_view"] = "▶";
            
                      
            _tbl.Rows.Add(dt_row);
        }


        private void Truck_Statistic_EDI()
        {
            string sDate1, sDate2;
            string sCompany_ID, sCompany_Name, sB_Ref_No, sStatus;                     
            int iSeq = 0;
            int iReg_Count = 0;
            int iJob_Count = 0;
            int iOrder_Reg_Count = 0;
            int iOrder_Reg_Complete = 0;
            int iPickup_Plan_Count = 0;
            int iPickup_Actual_Count = 0;
            int iDown_Plan_Count = 0;
            int iDown_Actual_Count = 0;
            int iOrder_Cancel_Count = 0;
            int iOrder_Cancel_Complete_Count = 0;

            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            SqlDataReader dr_1, dr_2, dr_3;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl2.Clear(); Application.DoEvents();
            grd_List_EDI.DataSource = null; Application.DoEvents();

            //===== 원더 로지스틱스
            iSeq++;

            sCompany_ID = "WON189";
            sCompany_Name = "원더로지스";

            iReg_Count = 0;
            iJob_Count = 0;
            iOrder_Reg_Count = 0;
            iOrder_Reg_Complete = 0;
            iPickup_Plan_Count = 0;
            iPickup_Actual_Count = 0;
            iDown_Plan_Count = 0;
            iDown_Actual_Count = 0;
            iOrder_Cancel_Count = 0;
            iOrder_Cancel_Complete_Count = 0;

            dr_2 = f_om_booking.get_Booking_EDI_Truck_Status(sDate1, sDate2, sCompany_ID);
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    iReg_Count++;
                    
                    sB_Ref_No = dr_2["b_ref_no"].ToString().Trim();
                    dr_3 = f_om_truck_edi.get_Truck_EDI(sB_Ref_No);                   
                    if (dr_3.HasRows)
                    {
                        while (dr_3.Read())
                        {
                            iJob_Count++;
                            sStatus = dr_3["status"].ToString().Trim();

                            if(sStatus=="오더등록")
                                iOrder_Reg_Count++;
                            if (sStatus == "오더등록완료")
                                iOrder_Reg_Complete++;
                            if (sStatus == "상차준비예정")
                                iPickup_Plan_Count++;
                            if (sStatus == "상차완료")
                                iPickup_Actual_Count++;
                            if (sStatus == "하차준비예정")
                                iDown_Plan_Count++;
                            if(sStatus=="하차완료")
                                iDown_Actual_Count++;
                            if (sStatus == "오더취소")
                                iOrder_Cancel_Count++;
                            if (sStatus == "오더취소완료")
                                iOrder_Cancel_Complete_Count++;
                        }
                    }                   
                    dr_3.Close();                    
                }
            }
            dr_2.Close();

            display_Grid_DataSet2(iSeq.ToString(), sCompany_ID, sCompany_Name, iReg_Count, iJob_Count, iOrder_Reg_Count, iOrder_Reg_Complete, iPickup_Plan_Count, iPickup_Actual_Count,
                                 iDown_Plan_Count, iDown_Actual_Count, iOrder_Cancel_Count, iOrder_Cancel_Complete_Count);

            //===== ABC 로지스틱스
            iSeq++;

            sCompany_ID = "ABC008";
            sCompany_Name = "ABC로지스";

            iReg_Count = 0;
            iJob_Count = 0;
            iOrder_Reg_Count = 0;
            iOrder_Reg_Complete = 0;
            iPickup_Plan_Count = 0;
            iPickup_Actual_Count = 0;
            iDown_Plan_Count = 0;
            iDown_Actual_Count = 0;
            iOrder_Cancel_Count = 0;
            iOrder_Cancel_Complete_Count = 0;

            dr_2 = f_om_booking.get_Booking_EDI_Truck_Status(sDate1, sDate2, sCompany_ID);
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    iReg_Count++;

                    sB_Ref_No = dr_2["b_ref_no"].ToString().Trim();
                    dr_3 = f_om_truck_edi.get_Truck_EDI(sB_Ref_No);
                    if (dr_3.HasRows)
                    {
                        while (dr_3.Read())
                        {
                            iJob_Count++;
                            sStatus = dr_3["status"].ToString().Trim();

                            if (sStatus == "오더등록")
                                iOrder_Reg_Count++;
                            if (sStatus == "오더등록완료")
                                iOrder_Reg_Complete++;
                            if (sStatus == "상차준비예정")
                                iPickup_Plan_Count++;
                            if (sStatus == "상차완료")
                                iPickup_Actual_Count++;
                            if (sStatus == "하차준비예정")
                                iDown_Plan_Count++;
                            if (sStatus == "하차완료")
                                iDown_Actual_Count++;
                            if (sStatus == "오더취소")
                                iOrder_Cancel_Count++;
                            if (sStatus == "오더취소완료")
                                iOrder_Cancel_Complete_Count++;
                        }
                    }
                    dr_3.Close();
                }
            }
            dr_2.Close();

            display_Grid_DataSet2(iSeq.ToString(), sCompany_ID, sCompany_Name, iReg_Count, iJob_Count, iOrder_Reg_Count, iOrder_Reg_Complete, iPickup_Plan_Count, iPickup_Actual_Count,
                                 iDown_Plan_Count, iDown_Actual_Count, iOrder_Cancel_Count, iOrder_Cancel_Complete_Count);
               

            grd_List_EDI.DataSource = _tbl2;
            grd_List_EDI_View.RefreshData();
            grd_List_EDI.RefreshDataSource();


            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Grid_DataSet2(string sArg_Seq, string sArg_Company_ID, string sArg_Company_Name, int iArg_Reg_Count, int iArg_Job_Count, int iArg_Order_Reg_Count,
                                           int iArg_Order_Reg_Complete, int iArg_Pickup_Plan_Count, int iArg_Pickup_Actual_Count, int iArg_Down_Plan_Count, int iArg_Down_Actual_Count,
                                           int iArg_Order_Cancel_Count, int iArg_Order_Cancel_Complete_Count)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl2.NewRow();
            dt_row["seq"] = sArg_Seq;
            dt_row["truck_id"] = sArg_Company_ID;
            dt_row["truck_name"] = sArg_Company_Name;
            dt_row["reg_count"] = iArg_Reg_Count.ToString();
            dt_row["job_count"] = iArg_Job_Count.ToString();
            dt_row["order_reg_count"] = iArg_Order_Reg_Count.ToString();
            dt_row["order_reg_complete_count"] = iArg_Order_Reg_Complete.ToString();
            dt_row["pickup_plan_count"] = iArg_Pickup_Plan_Count.ToString();
            dt_row["pickup_actual_count"] = iArg_Pickup_Actual_Count.ToString();
            dt_row["down_plan_count"] = iArg_Down_Plan_Count.ToString();
            dt_row["down_actual_count"] = iArg_Down_Actual_Count.ToString();
            dt_row["order_cancel_count"] = iArg_Order_Cancel_Count.ToString();
            dt_row["order_cancel_complete_count"] = iArg_Order_Cancel_Complete_Count.ToString();
            dt_row["detail_view"] = "▶";

            _tbl2.Rows.Add(dt_row);
        }

        private void grd_List_EDI_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            if (e.Column.FieldName == "order_reg_count" || e.Column.FieldName == "order_reg_complete_count" || e.Column.FieldName == "pickup_plan_count"
                || e.Column.FieldName == "pickup_actual_count" || e.Column.FieldName == "down_plan_count" )
            {
                e.Appearance.ForeColor = Color.White;
                e.Appearance.BackColor = Color.Red;
            }
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            if (e.Column.FieldName == "no_tracing_count" || e.Column.FieldName == "no_pickup_date_count" || e.Column.FieldName == "no_pickup_time_count"
                || e.Column.FieldName == "no_down_date_count" || e.Column.FieldName == "no_down_time_count")
            {
                e.Appearance.ForeColor = Color.White;
                e.Appearance.BackColor = Color.Red;
                
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Hide();
            this.Close();
        }

        private void grd_List_View_RowCellClick(object sender, DevExpress.XtraGrid.Views.Grid.RowCellClickEventArgs e)
        {
            //=====
            int iRowHandle;
            string sField_Name;
           
            //=====
            iRowHandle = e.RowHandle;          
            sField_Name = e.Column.FieldName;

            if (iRowHandle >= 0)
            {
                if (sField_Name == "detail_view" )
                {
                    

                    //===== Multi Window
                    if (_frmTruck_Web_Status == null) _frmTruck_Web_Status = new frmTruck_Web_Status();
                    if (_frmTruck_Web_Status.IsDisposed == true) _frmTruck_Web_Status = new frmTruck_Web_Status();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmTruck_Web_Status.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmTruck_Web_Status = new frmTruck_Web_Status();
                            _frmTruck_Web_Status.MdiParent = this.MdiParent;
                            _frmTruck_Web_Status.Show();
                            _frmTruck_Web_Status.dtm_Date1.Text = dtm_Date1.Text;
                            _frmTruck_Web_Status.dtm_Date2.Text = dtm_Date2.Text;
                            _frmTruck_Web_Status.cbo_Truck_Code.Text = grd_List_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                            _frmTruck_Web_Status.cmd_Search_Click(null, null);

                        }
                        else
                        {
                            _frmTruck_Web_Status.MdiParent = this.MdiParent;
                            _frmTruck_Web_Status.Show();
                            _frmTruck_Web_Status.dtm_Date1.Text = dtm_Date1.Text;
                            _frmTruck_Web_Status.dtm_Date2.Text = dtm_Date2.Text;
                            _frmTruck_Web_Status.cbo_Truck_Code.Text = grd_List_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                            _frmTruck_Web_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmTruck_Web_Status frm = new frmTruck_Web_Status();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();                      
                        frm.dtm_Date1.Text = dtm_Date1.Text;
                        frm.dtm_Date2.Text = dtm_Date2.Text;
                        frm.cbo_Truck_Code.Text = grd_List_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                        frm.cmd_Search_Click(null, null);
                    }


                }
            }


        }

        private void grd_List_EDI_View_RowCellClick(object sender, DevExpress.XtraGrid.Views.Grid.RowCellClickEventArgs e)
        {
            //=====
            int iRowHandle;
            string sField_Name;

            //=====
            iRowHandle = e.RowHandle;
            sField_Name = e.Column.FieldName;

            if (iRowHandle >= 0)
            {
                if (sField_Name == "detail_view")
                {


                    //===== Multi Window
                    if (_frmTruck_Status == null) _frmTruck_Status = new frmTruck_Status();
                    if (_frmTruck_Status.IsDisposed == true) _frmTruck_Status = new frmTruck_Status();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(_frmTruck_Status.GetType(), frmMain._Main_Frm))
                        {
                            //=====
                            _frmTruck_Status = new frmTruck_Status();
                            _frmTruck_Status.MdiParent = this.MdiParent;
                            _frmTruck_Status.Show();
                            _frmTruck_Status.cbo_Booking_Pickup.Text = "Pickup Date";
                            _frmTruck_Status.dtm_Date1.Text = dtm_Date1.Text;
                            _frmTruck_Status.dtm_Date2.Text = dtm_Date2.Text;
                            _frmTruck_Status.pop_FM_CS.Text = "";
                            _frmTruck_Status.txt_FM_CS_Name.Text = "";
                            _frmTruck_Status.cbo_Truck_Code.Text = grd_List_EDI_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                            _frmTruck_Status.cmd_Search_Click(null, null);

                        }
                        else
                        {
                            _frmTruck_Status.MdiParent = this.MdiParent;
                            _frmTruck_Status.Show();
                            _frmTruck_Status.cbo_Booking_Pickup.Text = "Pickup Date";
                            _frmTruck_Status.dtm_Date1.Text = dtm_Date1.Text;
                            _frmTruck_Status.dtm_Date2.Text = dtm_Date2.Text;
                            _frmTruck_Status.pop_FM_CS.Text = "";
                            _frmTruck_Status.txt_FM_CS_Name.Text = "";
                            _frmTruck_Status.cbo_Truck_Code.Text = grd_List_EDI_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                            _frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmTruck_Status frm = new frmTruck_Status();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();
                        frm.cbo_Booking_Pickup.Text = "Pickup Date";
                        frm.dtm_Date1.Text = dtm_Date1.Text;
                        frm.dtm_Date2.Text = dtm_Date2.Text;
                        frm.cbo_Truck_Code.Text = grd_List_EDI_View.GetRowCellValue(iRowHandle, "truck_name").ToString();
                        frm.cmd_Search_Click(null, null);
                    }


                }
            }
        }

    }
}