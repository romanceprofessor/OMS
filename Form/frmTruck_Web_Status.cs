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

namespace OMS.Form
{
    public partial class frmTruck_Web_Status : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();

        int iPickup_Date_count;
        int iPickup_Time_Count;
        int iDown_Date_Count;
        int iDown_Time_Count;

        public frmTruck_Web_Status()
        {
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private DataTable CreateTable()
        {

            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("b_ref_no", typeof(string));
            _tbl.Columns.Add("booking_no", typeof(string));
            _tbl.Columns.Add("booking_dt", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("carrier_name", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));          
            _tbl.Columns.Add("cntr_type_qty", typeof(string));
            _tbl.Columns.Add("g_wt", typeof(string));
            _tbl.Columns.Add("remark", typeof(string));
            _tbl.Columns.Add("fm_cs_id", typeof(string));
            _tbl.Columns.Add("pickup_tm", typeof(string));
            _tbl.Columns.Add("up_place", typeof(string));
            _tbl.Columns.Add("pickup_place", typeof(string));
            _tbl.Columns.Add("pickup_tel", typeof(string));
            _tbl.Columns.Add("pickup_pic", typeof(string));
            _tbl.Columns.Add("down_place", typeof(string));
            _tbl.Columns.Add("bring_place", typeof(string));
            _tbl.Columns.Add("bring_tel", typeof(string));
            _tbl.Columns.Add("bring_pic", typeof(string));
            _tbl.Columns.Add("truck_id", typeof(string));
            _tbl.Columns.Add("truck_name", typeof(string));
            _tbl.Columns.Add("truck_pic_name", typeof(string));
            _tbl.Columns.Add("truck_pic_mail", typeof(string));
            _tbl.Columns.Add("truck_pickup_mail_order_tm", typeof(string));
            _tbl.Columns.Add("tracing_check", typeof(string));
            _tbl.Columns.Add("io", typeof(string));
            _tbl.Columns.Add("sa", typeof(string)); 
            

            return _tbl;
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            string sB_Ref_No, sSeq, sCargo_Type, sTracing_Cntr_Type, sT_W, sTracing_Cntr_No, sTracing_Seal_No, sTracing_Truck_No, sTracing_Truck_Name, sTruck_Name, sTracing_Truck_Mobile, sTruck_pickup_actual_day, sTruck_pickup_actual_time;
            string sTruck_arrival_actual_day, sTruck_arrival_actual_time, sRemark, sTracing_Remark, sTracing_Delivery_Cost;
            string sBooking_No, sBooking_Dt, sCust_Name, sCarrier_Name, sShip_Type, sCntr_Type_Qty, sG_Wt, sFM_CS_ID, sTruck_Pickup_TM_Temp, sPickup_tm, sUp_Place;
            string sPickup_Place, sPickup_Tel, sPickup_Pic, sDown_Place, sBring_Place, sBring_Tel, sBring_Pic, sTruck_ID, sTruck_Pic_Name, sTruck_Pic_Mail, sTruck_Pickup_Mail_Order_Temp, sTruck_Pickup_Mail_Order_tm;
            string sTracing_Check;
            string sDate1, sDate2, sTruck_Code;
            int iSeq = 0, iTracing_Seq = 0, iAll_Tracing_Count = 0, iError_Tracing_Count = 0;
            string sIO, sSA;

            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            txt_All_Tracing_Count.Text = "";
            txt_Error_Tracing_Count.Text = "";

            iPickup_Date_count = 0;
            iPickup_Time_Count = 0;
            iDown_Date_Count = 0;
            iDown_Time_Count = 0;

            if (cbo_Truck_Code.Text.Trim() == "(주)한트럭")
                sTruck_Code = "HAN708";
            else if (cbo_Truck_Code.Text.Trim() == "삼익물류(주)")
                sTruck_Code = "SAM309  ";
            else if (cbo_Truck_Code.Text.Trim() == "디에이치엘컨시스(주)")
                sTruck_Code = "DHCO01";
            else if (cbo_Truck_Code.Text.Trim() == "와이에스엘로지텍(주)")
                sTruck_Code = "YSLO01";
            else if (cbo_Truck_Code.Text.Trim() == "덕원종합물류")
                sTruck_Code = "DUG001";
            else if (cbo_Truck_Code.Text.Trim() == "(주)하이로지스틱스")
                sTruck_Code = "HILO01";
            else if (cbo_Truck_Code.Text.Trim() == "(주) 수연지엘에스")
                sTruck_Code = "SOZL01";
            else if (cbo_Truck_Code.Text.Trim() == "(주)수연지엘에스부산지점")
                sTruck_Code = "SOZL02";
            else 
                sTruck_Code = "";

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            dr_1 = f_om_booking.get_Booking_Web_Truck_Status(sDate1, sDate2, sTruck_Code);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iSeq++;

                    sB_Ref_No = dr_1["b_ref_no"].ToString().Trim();
                    sBooking_No = dr_1["booking_no"].ToString().Trim();
                   
                    if (dr_1["booking_dt"].ToString().Trim().Length == 8)
                        sBooking_Dt = Common.convert_8_DateTime(dr_1["booking_dt"].ToString().Trim());
                    else
                        sBooking_Dt = dr_1["booking_dt"].ToString().Trim();

                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sCarrier_Name = dr_1["carrier_name"].ToString().Trim();

                    if (dr_1["ship_type"].ToString().Trim() == "O")
                    {
                        sShip_Type = "Outbound-";
                        sIO = "O";
                    }
                    else
                    {
                        sShip_Type = "Inbound-";
                        sIO = "I";
                    }

                    sCntr_Type_Qty = "0";
                    if (dr_1["ship_method"].ToString().Trim() == "S" && dr_1["fcl_lcl"].ToString().Trim() == "F")
                    {
                        sCargo_Type = "FCL";                      
                        if (dr_1["cntr_qty"].ToString().Trim() != "")
                        {
                            sCntr_Type_Qty =   dr_1["cntr_qty"].ToString().Trim();
                        }

                        sSA = "S";
                    }
                    else
                    {
                        if (dr_1["ship_method"].ToString().Trim() == "A")
                        {
                            sCargo_Type = sShip_Type + "AIR";
                            sSA = "A";
                        }
                        else
                        {
                            sCargo_Type = sShip_Type + "LCL";
                            sSA = "S";
                        }
                        sCntr_Type_Qty = dr_1["pkg_qty"].ToString().Trim();                        
                    }

                    
                    sG_Wt = dr_1["g_wt"].ToString().Trim();
                    if (sG_Wt != "")
                    {
                        if (char.IsDigit(sG_Wt, 0))
                            sG_Wt = string.Format("{0:#,##0.##}", double.Parse(sG_Wt));
                    }

                    sRemark = dr_1["remark_1"].ToString().Trim().Replace("\r\n", " ");
                    sFM_CS_ID = dr_1["fm_cs_id"].ToString().Trim();
                                                                       

                    //===== Pickup 요청일
                    if (dr_1["pickup_tm"].ToString().Trim().Length == 12)
                    {
                        sTruck_Pickup_TM_Temp = Common.convert_12_DateTime(dr_1["pickup_tm"].ToString().Trim());
                    }
                    else if (dr_1["pickup_tm"].ToString().Trim().Length == 8)
                    {
                        sTruck_Pickup_TM_Temp = Common.convert_8_DateTime(dr_1["pickup_tm"].ToString().Trim());
                    }
                    else
                        sTruck_Pickup_TM_Temp = dr_1["truck_pickup_mail_order_tm"].ToString().Trim();

                    sPickup_tm = sTruck_Pickup_TM_Temp;                    

                    sUp_Place = dr_1["up_place"].ToString().Trim();
                    sPickup_Place = dr_1["pickup_place"].ToString().Trim();
                    sPickup_Tel = dr_1["pickup_tel"].ToString().Trim();
                    sPickup_Pic = dr_1["pickup_pic"].ToString().Trim();
                    sDown_Place = dr_1["down_place"].ToString().Trim();
                    sBring_Place = dr_1["bring_place"].ToString().Trim();
                    sBring_Tel = dr_1["bring_tel"].ToString().Trim();
                    sBring_Pic = dr_1["bring_pic"].ToString().Trim();
                    sTruck_ID = dr_1["truck_id"].ToString().Trim();
                    sTruck_Name = dr_1["truck_name"].ToString().Trim();
                    sTruck_Pic_Name = dr_1["truck_pic_name"].ToString().Trim();
                    sTruck_Pic_Mail = dr_1["truck_pic_mail"].ToString().Trim();
              
                                                                   
                    //===== 픽업 요청 메일 발송일
                    if (dr_1["truck_pickup_mail_order_tm"].ToString().Trim().Length == 12)
                    {
                        sTruck_Pickup_Mail_Order_Temp = Common.convert_12_DateTime(dr_1["truck_pickup_mail_order_tm"].ToString().Trim());
                    }
                    else if (dr_1["truck_pickup_mail_order_tm"].ToString().Trim().Length == 8)
                    {
                        sTruck_Pickup_Mail_Order_Temp = Common.convert_8_DateTime(dr_1["truck_pickup_mail_order_tm"].ToString().Trim());
                    }
                    else
                        sTruck_Pickup_Mail_Order_Temp = dr_1["truck_pickup_mail_order_tm"].ToString().Trim();

                    sTruck_Pickup_Mail_Order_tm = sTruck_Pickup_Mail_Order_Temp;

                    dr_2 = f_web_truck_trans_info.get_Truck_Trans(sB_Ref_No);
                    if (dr_2.HasRows)
                        sTracing_Check = "Y";
                    else
                    {
                        sTracing_Check = "N";
                        iError_Tracing_Count++;
                    }
                    dr_2.Close();
                    iAll_Tracing_Count++;

                    display_Grid_DataSet(iSeq.ToString(), sB_Ref_No, sBooking_No, sBooking_Dt, sCust_Name, sCarrier_Name, sShip_Type, sCargo_Type, sCntr_Type_Qty, sG_Wt, sRemark, sFM_CS_ID, sPickup_tm,
                                        sUp_Place, sPickup_Place, sPickup_Tel, sPickup_Pic, sDown_Place, sBring_Place, sBring_Tel, sBring_Pic, sTruck_ID, sTruck_Name, sTruck_Pic_Name, sTruck_Pic_Mail, sTruck_Pickup_Mail_Order_tm, sTracing_Check, sIO, sSA);

                    iTracing_Seq = 0;
                    dr_2 = f_web_truck_trans_info.get_Truck_Trans(sB_Ref_No);
                    if (dr_2.HasRows)
                    {
                        //===== Sub Title
                        display_Grid_DataSet(iSeq.ToString(), "기사명", "", "H/P", "운송료", "Remark", "Sub No", "", "", "", "", sFM_CS_ID, "Container No",
                                        "Pickup(날짜)", "Pickup(시간)", "", "", "Down(날짜)", "Down(시간)", "", "", "", "차량 No", "", "", "Seal No", "Y","","");

                        while (dr_2.Read())
                        {
                            iTracing_Seq++;
                            //===== Tracing Data
                                                                           
                            sTracing_Cntr_No = dr_2["cntr_no"].ToString().Trim();
                            sTracing_Seal_No = dr_2["seal_no"].ToString().Trim();
                            sTracing_Truck_No = dr_2["truck_no"].ToString().Trim();
                            sTracing_Truck_Name = dr_2["trucker_name"].ToString().Trim();
                            sTracing_Truck_Mobile = dr_2["trucker_mobile"].ToString().Trim();
                            if (dr_2["truck_pickup_actual_tm"].ToString().Trim().Length == 12)
                            {

                                sTruck_pickup_actual_day = dr_2["truck_pickup_actual_tm"].ToString().Trim().Substring(0, 8);
                                sTruck_pickup_actual_day = Common.convert_8_DateTime(sTruck_pickup_actual_day);
                                sTruck_pickup_actual_time = dr_2["truck_pickup_actual_tm"].ToString().Trim().Substring(8, 4);
                                sTruck_pickup_actual_time = Common.convert_4_Time(sTruck_pickup_actual_time);
                            }
                            else if (dr_2["truck_pickup_actual_tm"].ToString().Trim().Length == 8)
                            {
                               
                                sTruck_pickup_actual_day = dr_2["truck_pickup_actual_tm"].ToString().Trim().Substring(0, 8);
                                sTruck_pickup_actual_day = Common.convert_8_DateTime(sTruck_pickup_actual_day);
                                sTruck_pickup_actual_time = "";
                            }
                            else
                            {
                                sTruck_pickup_actual_day = "";
                                sTruck_pickup_actual_time = "";
                            }

                            if (dr_2["truck_arrival_actual_tm"].ToString().Trim().Length == 12)
                            {
                                sTruck_arrival_actual_day = dr_2["truck_arrival_actual_tm"].ToString().Trim().Substring(0, 8);
                                sTruck_arrival_actual_day = Common.convert_8_DateTime(sTruck_arrival_actual_day);
                                sTruck_arrival_actual_time = dr_2["truck_arrival_actual_tm"].ToString().Trim().Substring(8, 4);
                                sTruck_arrival_actual_time = Common.convert_4_Time(sTruck_arrival_actual_time);
                            }
                            else if (dr_2["truck_pickup_actual_tm"].ToString().Trim().Length == 8)
                            {
                                sTruck_arrival_actual_day = dr_2["truck_arrival_actual_tm"].ToString().Trim().Substring(0, 8);
                                sTruck_arrival_actual_day = Common.convert_8_DateTime(sTruck_arrival_actual_day);
                                sTruck_arrival_actual_time = "";
                            }
                            else
                            {
                                sTruck_arrival_actual_day = "";
                                sTruck_arrival_actual_time = "";
                            }

                            sTracing_Remark = dr_2["remark"].ToString().Trim();
                            sTracing_Delivery_Cost = dr_2["delivery_cost"].ToString().Trim();


                            if (sTruck_pickup_actual_day == "")
                                iPickup_Date_count++;

                            if (sTruck_pickup_actual_time == "")
                                iPickup_Time_Count++;

                            if (sTruck_arrival_actual_day == "")
                                iDown_Date_Count++;

                            if (sTruck_arrival_actual_time == "")
                                iDown_Time_Count++;

                            //=====
                            display_Grid_DataSet(iSeq.ToString(), sTracing_Truck_Name, "", sTracing_Truck_Mobile, sTracing_Delivery_Cost, sTracing_Remark, iTracing_Seq.ToString() + ")", "", "", "", "", sFM_CS_ID, sTracing_Cntr_No,
                                        sTruck_pickup_actual_day, sTruck_pickup_actual_time, "", "", sTruck_arrival_actual_day, sTruck_arrival_actual_time, "", "", "", sTracing_Truck_No, "", "", sTracing_Seal_No, "D", "","");
                        }
                    }
                    dr_2.Close();

                    Application.DoEvents();
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            txt_All_Tracing_Count.Text = iAll_Tracing_Count.ToString();
            txt_Error_Tracing_Count.Text = iError_Tracing_Count.ToString();

            txt_Pickup_Date_NoData.Text = iPickup_Date_count.ToString();
            txt_Pickup_Time_NoData.Text = iPickup_Time_Count.ToString();
            txt_Down_Date_NoData.Text = iDown_Date_Count.ToString();
            txt_Down_Time_NoData.Text = iDown_Time_Count.ToString();
           
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }


     
        private void display_Grid_DataSet(string sArg_Seq, string sArg_B_Ref_No, string sArg_Booking_No, string sArg_Booking_Dt, string sArg_Cust_Name, string sArg_Carrier_Name, string sArg_Ship_Type, 
                             string sArg_Cargo_Type, string sArg_Cntr_Type_Qty, string sArg_G_Wt, string sArg_Remark, string sArg_FM_CS_ID, string sArg_Pickup_tm, string sArg_Up_Place, 
                             string sArg_Pickup_Place, string sArg_Pickup_Tel,  string sArg_Pickup_Pic, string sArg_Down_Place, string sArg_Bring_Place, string sArg_Bring_Tel,
                             string sArg_Bring_Pic, string sArg_Truck_ID, string sArg_Truck_Name, string sArg_Truck_Pic_Name, string sArg_Truck_Pic_Mail, string sArg_Truck_Pickup_Mail_Order_tm, string sArg_Tracing_Check, string sArg_IO, string sArg_SA)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
            dt_row["seq"] = sArg_Seq;
            dt_row["b_ref_no"] = sArg_B_Ref_No;
            dt_row["booking_no"] = sArg_Booking_No;
            dt_row["booking_dt"] = sArg_Booking_Dt;
            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["carrier_name"] = sArg_Carrier_Name;
            dt_row["ship_type"] = sArg_Ship_Type + sArg_Cargo_Type;           
            dt_row["cntr_type_qty"] = sArg_Cntr_Type_Qty;
            dt_row["g_wt"] = sArg_G_Wt;
            dt_row["remark"] = sArg_Remark;
            dt_row["fm_cs_id"] = sArg_FM_CS_ID;
            dt_row["pickup_tm"] = sArg_Pickup_tm;
            dt_row["up_place"] = sArg_Up_Place;
            dt_row["pickup_place"] = sArg_Pickup_Place;
            dt_row["pickup_tel"] = sArg_Pickup_Tel;
            dt_row["pickup_pic"] = sArg_Pickup_Pic;
            dt_row["down_place"] = sArg_Down_Place;
            dt_row["bring_place"] = sArg_Bring_Place;
            dt_row["bring_tel"] = sArg_Bring_Tel;
            dt_row["bring_pic"] = sArg_Bring_Pic;
            dt_row["truck_id"] = sArg_Truck_ID;
            dt_row["truck_name"] = sArg_Truck_Name;
            dt_row["truck_pic_name"] = sArg_Truck_Pic_Name;
            dt_row["truck_pic_mail"] = sArg_Truck_Pic_Mail;
            dt_row["truck_pickup_mail_order_tm"] = sArg_Truck_Pickup_Mail_Order_tm;
            dt_row["tracing_check"] = sArg_Tracing_Check;
            dt_row["io"] = sArg_IO;
            dt_row["sa"] = sArg_SA;
                                                   
            _tbl.Rows.Add(dt_row);
        }

        private void frmLiquidation_Status_Load(object sender, EventArgs e)
        {
            //cmd_Search_Click(null, null);
            if (dtm_Date1.Text.Trim()=="")
                dtm_Date1.Text = DateTime.Today.AddDays(-30).ToString("yyyy-MM-dd");
            if (dtm_Date2.Text.Trim() == "")
                dtm_Date2.Text = DateTime.Today.AddDays(+10).ToString("yyyy-MM-dd");
        }       

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sSeq, sCust_Name, sDB, sI_Erp, sI_Cus, sI_Bom, sI_Wh, sP_Ins, sP_Lgc, sP_Com, sMoney_Status, sRemark;
            string sMaintenance_Price, sMaintenance_Memo, sPic_Name, sPic_Email, sPic_Tel;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            sResult = f_lq_dev_status.delete_Liquidation_Status();     //===== 수책 개발 현황 자료 삭제

            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                sSeq = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["seq"]).ToString().Trim();
                sCust_Name = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["cust_name"]).ToString().Trim();
                sDB = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["db"]).ToString().Trim();
                sI_Erp = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["i_erp"]).ToString().Trim();
                sI_Cus = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["i_cus"]).ToString().Trim();
                sI_Bom = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["i_bom"]).ToString().Trim();
                sI_Wh = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["i_wh"]).ToString().Trim();
                sP_Ins = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["p_ins"]).ToString().Trim();
                sP_Lgc = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["p_lgc"]).ToString().Trim();
                sP_Com = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["p_com"]).ToString().Trim();
                sMoney_Status = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["money_status"]).ToString().Trim();
                sRemark = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["remark"]).ToString().Trim();

                sMaintenance_Price = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["maintenance_price"]).ToString().Trim();
                sMaintenance_Memo = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["maintenance_memo"]).ToString().Trim();
                sPic_Name = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["pic_name"]).ToString().Trim();
                sPic_Email = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["pic_email"]).ToString().Trim();
                sPic_Tel = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["pic_tel"]).ToString().Trim();                

                //=====
                sResult = f_lq_dev_status.save_Liquidation_Status(sSeq, sCust_Name, sDB, sI_Erp, sI_Cus, sI_Bom, sI_Wh, sP_Ins, sP_Lgc, sP_Com, sMoney_Status, sRemark,               
                                                                  sMaintenance_Price, sMaintenance_Memo, sPic_Name, sPic_Email, sPic_Tel);
            }
         
            cmd_Search_Click(null, null);
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void grd_List_View_RowCellStyle_1(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            string sPickup_TM, sTracing_Check;
            string sup_place, spickup_place, sdown_place, sbring_place;

            //=====issue_date
            sPickup_TM = grd_List_View.GetRowCellDisplayText(e.RowHandle, "pickup_tm");
            sTracing_Check = grd_List_View.GetRowCellDisplayText(e.RowHandle, "tracing_check");

            if (sPickup_TM == "Container No" && e.Column.FieldName != "seq")
            {                
                e.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
                e.Appearance.BackColor = Color.LightGray;
                e.Appearance.ForeColor = Color.Black;               
            }

            //===== Tracing Data 있음
            if (sTracing_Check == "D")
            {
                e.Appearance.ForeColor = Color.Green;

                sup_place = grd_List_View.GetRowCellDisplayText(e.RowHandle, "up_place");
                spickup_place = grd_List_View.GetRowCellDisplayText(e.RowHandle, "pickup_place");
                sdown_place = grd_List_View.GetRowCellDisplayText(e.RowHandle, "down_place");
                sbring_place = grd_List_View.GetRowCellDisplayText(e.RowHandle, "bring_place");

                if (e.Column.FieldName == "up_place")
                {
                    if (sup_place == "")
                    {
                        e.Appearance.BackColor = Color.LightSeaGreen;                        
                    }
                }
                if (e.Column.FieldName == "pickup_place")
                {
                    if (spickup_place == "")
                    {
                        e.Appearance.BackColor = Color.LightSeaGreen;                        
                    }
                }
                if (e.Column.FieldName == "down_place")
                {
                    if (sdown_place == "")
                    {
                        e.Appearance.BackColor = Color.LightSeaGreen;                       
                    }
                }
                if (e.Column.FieldName == "bring_place")
                {
                    if (sbring_place == "")
                    {
                        e.Appearance.BackColor = Color.LightSeaGreen;                       
                    }
                }               

            }

            //===== Tracing Data 없음
            if (sTracing_Check=="N")
            {               
                e.Appearance.ForeColor = Color.Red;                
            }
           
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name, sB_Ref_No;
            int iColumn, iRowHandle;

            sField_Name = grd_List_View.FocusedColumn.FieldName;

            iRowHandle = grd_List_View.FocusedRowHandle;

            iColumn = grd_List_View.FocusedColumn.ColumnHandle;

            if(sField_Name == "b_ref_no")
                if (iRowHandle >= 0)
                {
                    //=====
                    if (grd_List_View.GetRowCellValue(iRowHandle, "io").ToString() == "" || grd_List_View.GetRowCellValue(iRowHandle, "sa").ToString() == "")
                        return;

                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    sB_Ref_No = grd_List_View.GetRowCellValue(iRowHandle, "b_ref_no").ToString().Trim();

                    if(grd_List_View.GetRowCellValue(iRowHandle, "io").ToString() == "I" && grd_List_View.GetRowCellValue(iRowHandle, "sa").ToString() == "S")
                    {
                        //=====
                        if (frmMain._frmBookingInput_SI == null) frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                        if (frmMain._frmBookingInput_SI.IsDisposed == true) frmMain._frmBookingInput_SI = new frmBookingInput_SI();

                        if (Properties.Settings.Default.Multi_Window != "Y")
                        {
                            if (Common.formIsExist(frmMain._frmBookingInput_SI.GetType(), frmMain._Main_Frm))
                            {
                                //=====
                                frmMain._frmBookingInput_SI = new frmBookingInput_SI();
                                frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SI.Show();
                                frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                frmMain._frmBookingInput_SI.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SI.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SI.Show();
                                frmMain._frmBookingInput_SI.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_SI _frm = new frmBookingInput_SI();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (grd_List_View.GetRowCellValue(iRowHandle, "io").ToString() == "I" && grd_List_View.GetRowCellValue(iRowHandle, "sa").ToString() == "A")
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
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput.Show();
                                frmMain._frmBookingInput.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput _frm = new frmBookingInput();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (grd_List_View.GetRowCellValue(iRowHandle, "io").ToString() == "O" && grd_List_View.GetRowCellValue(iRowHandle, "sa").ToString() == "S")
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
                                frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SO.Show();
                                frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                frmMain._frmBookingInput_SO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_SO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_SO.Show();
                                frmMain._frmBookingInput_SO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_SO _frm = new frmBookingInput_SO();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    if (grd_List_View.GetRowCellValue(iRowHandle, "io").ToString() == "O" && grd_List_View.GetRowCellValue(iRowHandle, "sa").ToString() == "A")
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
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                            else
                            {
                                //=====
                                frmMain._frmBookingInput_AO.MdiParent = this.MdiParent;
                                frmMain._frmBookingInput_AO.txt_B_REF_No.Text = sB_Ref_No;
                                frmMain._frmBookingInput_AO.Show();
                                frmMain._frmBookingInput_AO.cmd_Search_Click(null, null);
                            }
                        }
                        else
                        {
                            //=====
                            frmBookingInput_AO _frm = new frmBookingInput_AO();
                            _frm.MdiParent = this.MdiParent;
                            _frm.txt_B_REF_No.Text = sB_Ref_No;
                            _frm.Show();
                            _frm.cmd_Search_Click(null, null);
                        }
                    }

                    Cursor.Current = Cursors.Default; Application.DoEvents();

                }
        }

        private void cmd_Make_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|";
            dlg.FileName = "Truck_Web_Status" + Common.comVarUserDate;
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName + ".xlsx");
                Application.DoEvents();
                XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
    }
}