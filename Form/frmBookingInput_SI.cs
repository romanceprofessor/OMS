using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;

using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;

using OMS.SQL;
using OMS.Report;

using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraReports.UI;
using DevExpress.XtraSplashScreen;
using OMS.Properties;
using F_LOGIS_CODE.Form;
using System.IO;
using System.Net.Mail;
using Microsoft.WindowsAPICodePack.Dialogs;
using ListViewColumSortDLL;

using System.Net.Sockets;
using System.Threading;
using System.Threading.Tasks;
using System.Text;
namespace OMS.Form
{
    public partial class frmBookingInput_SI : DevExpress.XtraEditors.XtraForm
    {        
        //=====
        string sDocument_Path = @"\\203.242.219.180\Document\";   //=== New Network
        Point PanelMouseDownLocation;

        private TcpClient tcpClient;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();
        DataTable dt_4 = new DataTable();
        DataTable _tbl = new DataTable();
        SqlDataReader dr_1, dr_2;

        public frmBookingInput_SI()
        {
            //=====
            InitializeComponent();

            
        }

        
        private void frmBookingInput_Load(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Text = Common.comVarUserID;
            txt_FM_CS_Name.Text = Common.comVarUser_K_Name;

            string Container_Type = "";
            string Container_Unit = "";

            

            //=====
            tab_Booking.SelectedTabPage = tab_Main;

            //=====
            cbo_Ship_Method.Properties.Items.Add("OCEAN");
            //cbo_Ship_Method.Properties.Items.Add("AIR");
            cbo_Ship_Method.Text = "OCEAN";

            //=====
            //cbo_Ship_Type.Properties.Items.Add("OUTBOUND");
            cbo_Ship_Type.Properties.Items.Add("INBOUND");
            //cbo_Ship_Type.Properties.Items.Add("TRIANGLE");
            cbo_Ship_Type.Text = "INBOUND";

            //=====
            cbo_Term.Properties.Items.Add("CFR / PREPAID");
            cbo_Term.Properties.Items.Add("CIF / PREPAID");
            cbo_Term.Properties.Items.Add("CIP / PREPAID");
            cbo_Term.Properties.Items.Add("CPT / PREPAID");
            cbo_Term.Properties.Items.Add("DAP / PREPAID");
            cbo_Term.Properties.Items.Add("DAT / PREPAID");
            cbo_Term.Properties.Items.Add("DDP / PREPAID");
            cbo_Term.Properties.Items.Add("EXW / PREPAID");
            cbo_Term.Properties.Items.Add("FAS / PREPAID");
            cbo_Term.Properties.Items.Add("FCA / PREPAID");
            cbo_Term.Properties.Items.Add("FOB / PREPAID");
            cbo_Term.Properties.Items.Add("EXW / COLLECT");
            cbo_Term.Properties.Items.Add("FAS / COLLECT");
            cbo_Term.Properties.Items.Add("FCA / COLLECT");
            cbo_Term.Properties.Items.Add("FOB / COLLECT");
            cbo_Term.Text = "CFR / PREPAID";

            cbo_CargoType.Properties.Items.Add("CY/CY");
            cbo_CargoType.Properties.Items.Add("CY/CFS");
            cbo_CargoType.Properties.Items.Add("CY/DOOR");
            cbo_CargoType.Properties.Items.Add("CFS/CY");
            cbo_CargoType.Properties.Items.Add("CFS/CFS");
            cbo_CargoType.Properties.Items.Add("CFS/DOOR");
            cbo_CargoType.Properties.Items.Add("DOOR/CY");
            cbo_CargoType.Properties.Items.Add("DOOR/CFS");
            cbo_CargoType.Properties.Items.Add("DOOR/DOOR");
            cbo_CargoType.Properties.Items.Add("BULK");
            cbo_CargoType.Properties.Items.Add("BT/BT");
            cbo_CargoType.Properties.Items.Add("BT/FO");
            cbo_CargoType.Properties.Items.Add("FIO");
            cbo_CargoType.Properties.Items.Add("TRUCKING");
            cbo_CargoType.Properties.Items.Add("");
            cbo_CargoType.Text = "CY/CY";

            //=====
            cbo_CNT.Properties.Items.Add("1");
            cbo_CNT.Properties.Items.Add("2");
            cbo_CNT.Properties.Items.Add("3");
            cbo_CNT.Properties.Items.Add("4");
            cbo_CNT.Properties.Items.Add("5");
            cbo_CNT.Properties.Items.Add("6");
            cbo_CNT.Properties.Items.Add("7");
            cbo_CNT.Properties.Items.Add("8");
            cbo_CNT.Properties.Items.Add("9");
            cbo_CNT.Properties.Items.Add("10");          
           
            //=====
            dr_1 = f_co_container_type.get_ContainerType("Y");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    Container_Type = dr_1["c_code"].ToString().Trim();                    
                    cbo_CNTR.Properties.Items.Add(Container_Type);                    
                }
            }
            dr_1.Close();
            cbo_CNTR.Text = "20DV";
           

            dr_1 = f_om_unit.get_UNIT();
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                    cbo_UNIT.Properties.Items.Add(Container_Unit);                    
                }
            }
            dr_1.Close();
            cbo_UNIT.Text = "CTN";

            //=====
            dr_1 = f_co_user.get_USER(Common.comVarUserID);
            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();

                if (dr_1["oms_url1"].ToString().Trim() == "")
                    txtPath.Text = @"\\203.242.218.62\export";
                else
                    txtPath.Text = dr_1["oms_url1"].ToString().Trim();

                if (dr_1["oms_url2"].ToString().Trim() == "")
                    txtPath2.Text = @"\\203.242.218.62\import";
                else
                    txtPath2.Text = dr_1["oms_url2"].ToString().Trim();

                if (dr_1["oms_url3"].ToString().Trim() == "")
                    txtPath3.Text = "";
                else
                    txtPath3.Text = dr_1["oms_url3"].ToString().Trim();

            }
            dr_1.Close();

            //===== 파일 위치 정보 가져오기
            cmd_Apply_Click(null, null);

            //=====
            //cbo_Ship_Method.Text = ""; cbo_Ship_Method.Text = "OCEAN";
            //cbo_Ship_Method_TextChanged(null, null);

        }
        
        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }        

        private void grd_FR_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            GridView view = sender as GridView;
            if (e.RowHandle == view.FocusedRowHandle)
                e.Appearance.BackColor = Color.Bisque;
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;

            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            //=====
            if (txt_WriteBy.Text != Common.comVarUserID)
            {
                XtraMessageBox.Show("The entered(Write By) is incorrect.    not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Delete...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            else
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            //===== ABC Truck Data가 없거나 오더취소완료일 경우에만 삭제 가능
            dr_1 = f_om_truck_edi.check_Truck_EDI(txt_B_REF_No.Text.Trim());
            if (dr_1.HasRows)
            {
                //=====
                dr_2 = f_om_truck_edi.check_Truck_EDI_Order_Cancle(txt_B_REF_No.Text.Trim());

                if (dr_2.HasRows)
                {
                    //=====
                    XtraMessageBox.Show("EDI Truck Data Status is Not Completed Cancle...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                else
                {
                    //=====
                    XtraMessageBox.Show("EDI Truck Data Found... not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                //=====
                dt_1 = f_om_booking.get_Booking(txt_B_REF_No.Text.Trim());

                if (dt_1.Rows.Count > 0)
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        SplashScreenManager.CloseForm(false);
                        Cursor.Current = Cursors.Default; Application.DoEvents();
                        return;
                    }

                    //===== Delete
                    cmd_Img_All_DEL_Click(null, null); //===== 파일 삭제
                    sResult = f_om_booking.delete_Booking(txt_B_REF_No.Text.Trim());
                    // [ 2016-06-03 김도연 ]                  
                    sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                    sResult = f_om_booking_frt.delete_Booking_frt(txt_B_REF_No.Text.Trim());
                    sResult = f_om_booking_modi_reason.delete_Booking_Modi_Reason(txt_B_REF_No.Text.Trim());
                    sResult = f_om_job_check.delete_Job_Check(txt_B_REF_No.Text.Trim(), pop_Cust_ID.Text.Trim());
                    sResult = f_om_cntr_seal.delete_CNTR_Seal(txt_B_REF_No.Text.Trim());
                    sResult = f_om_notics.delete_Notics("BOOKING", txt_B_REF_No.Text.Trim());
                    sResult = f_om_notics.delete_Notics("BOOKING_REPLY", txt_B_REF_No.Text.Trim());

                    //===== Biz Talk 
                    sResult = f_web_biz_send.delete_Web_Biz_Send(txt_B_REF_No.Text.Trim());

                    //===== Vietnam Biz Talk 
                    sResult = f_web_biz_send_vietnam.delete_Web_Biz_Send(txt_B_REF_No.Text.Trim());

                    //=====
                    frmBooking_Clear();
                    clear_Job_Process_Check();

                    txt_B_REF_No.Text = "";
                    txt_B_REF_No.Focus();
                }
                else
                {
                    //=====
                    XtraMessageBox.Show("Booking Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_B_REF_No.Focus();
                }

                dt_1.Dispose();

            }
            else
            {
                //=====
                XtraMessageBox.Show("Booking Referance No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_B_REF_No.Focus();
            }

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sSet_No = null;
            string sResult = null;
            string sHBL_No_Text = null;
            string sTime_Temp = "";
            
            //=====
            if (txt_Cust_Name.Text == "")
            {
                XtraMessageBox.Show("CustName을 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("SEA Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "AIR" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("AIR Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "AIR" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("AIR Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }            

            if (cbo_Ship_Method.Text == "OCEAN" && cbo_CargoType.Text == "")
            {
                XtraMessageBox.Show("Please Check CargoType... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cbo_CargoType.Focus();
                return;
            }
            //===== 마감 여부 Check
        //    if (rad_Lock.Checked == true)
        //    {
        //        XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
        //        return;
        //    }
        //    else
        //    {
        //        sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
        //        if (sResult == "Y")
        //        {
        //            XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
        //            return;
        //        }
        //    }
        //
        //    
        //
        //    if (pop_POL.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert POL ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        pop_POL.Focus();
        //        return;
        //    }
        //
        //    if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
        //    {
        //        XtraMessageBox.Show("You have to insert POL Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Port_1_ETD.Focus();
        //        return;
        //    }
        //
        //    if (txt_Vessel.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert Vessel ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        txt_Vessel.Focus();
        //        return;
        //    }
        //
        //    if (txt_Voyage.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert Voyage ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        txt_Voyage.Focus();
        //        return;
        //    }
        //
        //    if (pop_POD.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert POD ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        pop_POD.Focus();
        //        return;
        //    }
        //
        //    if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
        //    {
        //        XtraMessageBox.Show("You have to insert POD Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Port_1_ETA.Focus();
        //        return;
        //    }
        //    else //===== 전년도 입력값 차단 
        //    {
        //        string sSys_Date = null, sPort_ETA = null;
        //        sSys_Date = Common.comVarUserDate.Substring(0, 4);
        //        sPort_ETA = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "").Substring(0, 4);
        //        if((int.Parse(sPort_ETA) - int.Parse(sSys_Date)) < 0)
        //        {
        //            XtraMessageBox.Show("Year input is problem. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //            dtm_Port_1_ETA.Focus();
        //            return;
        //        }
        //    }
        //
        //    if (pop_Dli_Port_Code.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert Delivery Port ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        pop_Dli_Port_Code.Focus();
        //        return;
        //    }
        //
        //    if (dtm_Dli_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
        //    {
        //        XtraMessageBox.Show("You have to insert Delivery Port Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Dli_ETA.Focus();
        //        return;
        //    }
        //
        //    if (pop_FM_Sales.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert Sales Man ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        pop_FM_Sales.Focus();
        //        return;
        //    }
        //
        //    if (pop_FM_CS.Text.Trim() == "")
        //    {
        //        XtraMessageBox.Show("You have to insert C/S PIC ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        pop_FM_CS.Focus();
        //        return;
        //    }            
        //
        //    if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
        //    {
        //        XtraMessageBox.Show("Please check the POD date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Port_1_ETA.Focus();
        //        return;
        //    }
        //
        //    if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
        //    {
        //        XtraMessageBox.Show("Please check the POL date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Port_1_ETD.Focus();
        //        return;
        //    }
        //
        //    if (dtm_Dli_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
        //    {
        //        XtraMessageBox.Show("Please check the Delivery date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //        dtm_Dli_ETA.Focus();
        //        return;
        //    }

            //===== 시간 4자리 등록 체크
            sTime_Temp = "";
            sTime_Temp = txt_Pickup_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Delivery Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }
            
            sTime_Temp = "";
            sTime_Temp = txt_Doc_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Doc Close Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            sTime_Temp = "";
            sTime_Temp = txt_Cargo_Close_Time.Text.Trim().Replace(":", "").Replace("_", "");
            if (sTime_Temp != "")
            {
                if (sTime_Temp.Length != 4)
                {
                    XtraMessageBox.Show("Cargo Close Time setting error....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            //=====
            if (txt_B_REF_No.Text.Trim() == "" && (Common.comVarUserID == txt_WriteBy.Text.Trim() || txt_WriteBy.Text.Trim() == ""))
            {
                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();                

                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                //===== Back Office Data 저장 [2018.10.10 김철희]               
                if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Inbound_Doc_F_Name.Text.Trim() != "" || txt_Inbound_Doc2_F_Name.Text.Trim() != "")
                {
                    saveDocument_Image(sSet_No);
                    Application.DoEvents();
                }


                //===== Save Booking Code Table [ 2016-06-03 김도연 ] ( 스케줄 정보 )

                if (pop_Cnee.Text.Trim() != "" || txt_Inv_Number.Text.Trim() != "" || txt_Work_1.Text.Trim() != "" || txt_Work_2.Text.Trim() != "" || txt_Work_3.Text.Trim() != "" || txt_C_Agent_1.Text.Trim() != "" || txt_C_Agent_2.Text.Trim() != "" || txt_C_Agent_3.Text.Trim() != "" || txt_C_Agent_4.Text.Trim() != "" || txt_C_Agent_5.Text.Trim() != "")
                    sResult = f_om_b_add_customer.save_Booking_SI(this, sSet_No, Common.comVarUserID, "N", "NEW");               

                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());

                ////===== 업무팀에 Notics 통보
                //if (pop_FM_OP.Text.Trim() != "")
                //    sResult = f_om_notics.save_Notics("BOOKING", sSet_No, Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
                
                //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);
                cmd_DB_Sync.Visible = false;

                //===== 영업담당자 알림톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== 백오피스 직원 알림톡 전송
                if (chk_Back_Office_Input.Checked == true)
                    cmd_vietnam_Biz_Send_Click(null, null);

                //===== 고객에게 알림톡 전송
                if (chk_Biztalk_Send.Checked == true)
                    cmd_Katalk_Send_Click(null, null);
                
                //=====
                XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();

            }
            else
            {
                //===== Update 및 resave
                dt_1 = f_om_booking.get_Booking(txt_B_REF_No.Text.Trim());

                if (dt_1.Rows.Count == 0)
                {
                    //===== Booking Data 가 존재하지 않음.  새로 생성
                    XtraMessageBox.Show("Booking Note data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //===== Form Clear
                    frmBooking_Clear();

                    txt_B_REF_No.Text = "";
                    pop_Cust_ID.Focus();

                }
                else
                {
                    //=====
                    //if (Common.comVarOMS_Close_ACL != "Y")
                    //{
                    //    if (txt_WriteBy.Text != Common.comVarUserID)
                    //    {
                    //        //=====
                    //        pnl_Reason.Location = new Point(515, 15);
                    //        pnl_Reason.Visible = true;
                    //        mom_Reason.Text = "";
                    //        mom_Reason.Focus();
                    //        SplashScreenManager.CloseForm(false);
                    //        Cursor.Current = Cursors.Default;
                    //        //XtraMessageBox.Show("The entered(Write By) is incorrect.    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //        return;
                    //    }
                    //}

                    //===== Delete HBL No Table
                    sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                    //===== Save HBL No Table
                    for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                    {
                        sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                        if (i == 0)
                        {
                            sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                        }
                        else
                        {
                            sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                        }
                    }

                    //===== 다시 저장 Save (Update)
                    //sResult = f_om_booking.save_Booking(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
                    sResult = f_om_booking.update_Booking_SI(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    //===== Back Office Data 업데이트 [2018.10.10 김철희]                   
                    if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Inbound_Doc_F_Name.Text.Trim() != "" || txt_Inbound_Doc2_F_Name.Text.Trim() != "")
                    {
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        Application.DoEvents();
                    }

                    //=====
                    if (pop_Cnee.Text.Trim() != "" || txt_Inv_Number.Text.Trim() != "" || txt_Work_1.Text.Trim() != "" || txt_Work_2.Text.Trim() != "" || txt_Work_3.Text.Trim() != "" || txt_C_Agent_1.Text.Trim() != "" || txt_C_Agent_2.Text.Trim() != "" || txt_C_Agent_3.Text.Trim() != "" || txt_C_Agent_4.Text.Trim() != "" || txt_C_Agent_5.Text.Trim() != "")
                    {
                        sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                        sResult = f_om_b_add_customer.save_Booking_SI(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
                    }
                    else
                    {
                        sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                    }
                    Application.DoEvents();                                      

                    ////===== 업무팀에 Notics 통보
                    //sResult = f_om_notics.get_Notics("BOOKING", txt_B_REF_No.Text.Trim());

                    //if (sResult == "NOT")
                    //{
                    //    if (pop_FM_OP.Text.Trim() != "")
                    //        sResult = f_om_notics.save_Notics("BOOKING", txt_B_REF_No.Text.Trim(), Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
                    //}

                    //===== 영업담당자 알림톡 전송
                    cmd_Biz_Send_Click(null, null);

                    //===== 베트남 직원 비즈톡 전송
                    if (chk_Back_Office_Input.Checked == true)
                        cmd_vietnam_Biz_Send_Click(null, null);

                    //===== 고객에게 알림톡 전송
                    if (chk_Biztalk_Send.Checked == true)
                        cmd_Katalk_Send_Click(null, null);

                    //=====
                    cmd_Search_Click(null, null);

                    //=====
                    SplashScreenManager.CloseForm(false);
                    Cursor.Current = Cursors.Default; Application.DoEvents();

                    XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txt_B_REF_No.Focus();

                }
                dt_1.Dispose();
            }
            
            //=====
            if (chk_push.Checked) btn_push_Click(null, null);

            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
        }

        private void Save_Before_TruckOrder()
        {
            //=====
            string sSet_No = null;
            string sResult = null;
            string sHBL_No_Text = null;

            //=====
            if (txt_Cust_Name.Text == "") return;

            if (cbo_Ship_Method.Text == "OCEAN" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("SEA Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "AIR" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("AIR Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "AIR" && cbo_Ship_Type.Text == "OUTBOUND")
            {
                XtraMessageBox.Show("AIR Outbound Management에서 입력해주세요. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN" && cbo_CargoType.Text == "")
            {
                XtraMessageBox.Show("Please Check CargoType... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cbo_CargoType.Focus();
                return;
            }
            //===== 마감 여부 Check
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            else
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }



            if (pop_POL.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert POL ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_POL.Focus();
                return;
            }

            if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
            {
                XtraMessageBox.Show("You have to insert POL Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Port_1_ETD.Focus();
                return;
            }

            if (txt_Vessel.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert Vessel ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Vessel.Focus();
                return;
            }

            if (txt_Voyage.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert Voyage ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Voyage.Focus();
                return;
            }

            if (pop_POD.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert POD ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_POD.Focus();
                return;
            }

            if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
            {
                XtraMessageBox.Show("You have to insert POD Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Port_1_ETA.Focus();
                return;
            }
            else //===== 전년도 입력값 차단 
            {
                string sSys_Date = null, sPort_ETA = null;
                sSys_Date = Common.comVarUserDate.Substring(0, 4);
                sPort_ETA = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "").Substring(0, 4);
                if ((int.Parse(sPort_ETA) - int.Parse(sSys_Date)) < 0)
                {
                    XtraMessageBox.Show("Year input is problem. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Port_1_ETA.Focus();
                    return;
                }
            }

            if (pop_Dli_Port_Code.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert Delivery Port ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_Dli_Port_Code.Focus();
                return;
            }

            if (dtm_Dli_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "")
            {
                XtraMessageBox.Show("You have to insert Delivery Port Date ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Dli_ETA.Focus();
                return;
            }

            if (pop_FM_Sales.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert Sales Man ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_FM_Sales.Focus();
                return;
            }

            if (pop_FM_CS.Text.Trim() == "")
            {
                XtraMessageBox.Show("You have to insert C/S PIC ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_FM_CS.Focus();
                return;
            }

            if (dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
            {
                XtraMessageBox.Show("Please check the POD date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Port_1_ETA.Focus();
                return;
            }

            if (dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
            {
                XtraMessageBox.Show("Please check the POL date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Port_1_ETD.Focus();
                return;
            }

            if (dtm_Dli_ETA.Text.Trim().Replace("-", "").Replace("_", "").Replace(" ", "") == "00010101")
            {
                XtraMessageBox.Show("Please check the Delivery date.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Dli_ETA.Focus();
                return;
            }



            //=====
            if (txt_B_REF_No.Text.Trim() == "" && (Common.comVarUserID == txt_WriteBy.Text.Trim() || txt_WriteBy.Text.Trim() == ""))
            {
                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Save HBL No Table
                for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                {
                    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    if (i == 0)
                    {
                        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    }
                    else
                    {
                        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    }
                }
                Application.DoEvents();



                //===== Save Booking Main Table
                sResult = f_om_booking.save_Booking(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                //===== Back Office Data 저장 [2018.10.10 김철희]               
                if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Inbound_Doc_F_Name.Text.Trim() != "" || txt_Inbound_Doc2_F_Name.Text.Trim() != "")
                {
                    saveDocument_Image(sSet_No);
                    Application.DoEvents();
                }


                //===== Save Booking Code Table [ 2016-06-03 김도연 ] ( 스케줄 정보 )

                if (pop_Cnee.Text.Trim() != "" || txt_Inv_Number.Text.Trim() != "" || txt_Work_1.Text.Trim() != "" || txt_Work_2.Text.Trim() != "" || txt_Work_3.Text.Trim() != "" || txt_C_Agent_1.Text.Trim() != "" || txt_C_Agent_2.Text.Trim() != "" || txt_C_Agent_3.Text.Trim() != "" || txt_C_Agent_4.Text.Trim() != "" || txt_C_Agent_5.Text.Trim() != "")
                    sResult = f_om_b_add_customer.save_Booking_SI(this, sSet_No, Common.comVarUserID, "N", "NEW");
                
                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());

                ////===== 업무팀에 Notics 통보
                //if (pop_FM_OP.Text.Trim() != "")
                //    sResult = f_om_notics.save_Notics("BOOKING", sSet_No, Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");

                //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);
                cmd_DB_Sync.Visible = false;

                //===== 비즈톡 전송
                cmd_Biz_Send_Click(null, null);

                //===== 베트남 직원 비즈톡 전송
                if (chk_Back_Office_Input.Checked == true)
                    cmd_vietnam_Biz_Send_Click(null, null);

                //===== 고객에게 알림톡 전송
                if (chk_Biztalk_Send.Checked == true)
                    cmd_Katalk_Send_Click(null, null);

                //=====
                XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();

            }
            else
            {
                //===== Update 및 resave
                dt_1 = f_om_booking.get_Booking(txt_B_REF_No.Text.Trim());

                if (dt_1.Rows.Count == 0)
                {
                    //===== Booking Data 가 존재하지 않음.  새로 생성
                    XtraMessageBox.Show("Booking Note data not found.  New Data... Would you like to add the information...?   ", "[ New Data ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //===== Form Clear
                    frmBooking_Clear();

                    txt_B_REF_No.Text = "";
                    pop_Cust_ID.Focus();

                }
                else
                {
                    //=====
                    //if (Common.comVarOMS_Close_ACL != "Y")
                    //{
                    //    if (txt_WriteBy.Text != Common.comVarUserID)
                    //    {
                    //        //=====
                    //        pnl_Reason.Location = new Point(515, 15);
                    //        pnl_Reason.Visible = true;
                    //        mom_Reason.Text = "";
                    //        mom_Reason.Focus();
                    //        SplashScreenManager.CloseForm(false);
                    //        Cursor.Current = Cursors.Default;
                    //        //XtraMessageBox.Show("The entered(Write By) is incorrect.    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //        return;
                    //    }
                    //}

                    //===== Delete HBL No Table
                    sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
                    Application.DoEvents();

                    //===== Save HBL No Table
                    for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                    {
                        sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                        if (i == 0)
                        {
                            sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                        }
                        else
                        {
                            sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                        }
                    }

                    //===== 다시 저장 Save (Update)
                    //sResult = f_om_booking.save_Booking(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
                    sResult = f_om_booking.update_Booking_SI(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
                    Application.DoEvents();

                    //===== Back Office Data 업데이트 [2018.10.10 김철희]                   
                    if (txt_CIPL_F_Name.Text.Trim() != "" || txt_Customs_F_Name.Text.Trim() != "" || txt_Inbound_Doc_F_Name.Text.Trim() != "" || txt_Inbound_Doc2_F_Name.Text.Trim() != "")
                    {
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        Application.DoEvents();
                    }

                    //=====
                    if (pop_Cnee.Text.Trim() != "" || txt_Inv_Number.Text.Trim() != "" || txt_Work_1.Text.Trim() != "" || txt_Work_2.Text.Trim() != "" || txt_Work_3.Text.Trim() != "" || txt_C_Agent_1.Text.Trim() != "" || txt_C_Agent_2.Text.Trim() != "" || txt_C_Agent_3.Text.Trim() != "" || txt_C_Agent_4.Text.Trim() != "" || txt_C_Agent_5.Text.Trim() != "")
                    {
                        sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                        sResult = f_om_b_add_customer.save_Booking_SI(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
                    }
                    else
                    {
                        sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                    }
                    Application.DoEvents();                   

                    ////===== 업무팀에 Notics 통보
                    //sResult = f_om_notics.get_Notics("BOOKING", txt_B_REF_No.Text.Trim());

                    //if (sResult == "NOT")
                    //{
                    //    if (pop_FM_OP.Text.Trim() != "")
                    //        sResult = f_om_notics.save_Notics("BOOKING", txt_B_REF_No.Text.Trim(), Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
                    //}

                    //===== 비즈톡 전송
                    cmd_Biz_Send_Click(null, null);

                    //===== 베트남 직원 비즈톡 전송
                    if (chk_Back_Office_Input.Checked == true)
                        cmd_vietnam_Biz_Send_Click(null, null);

                    //===== 고객에게 알림톡 전송
                    if (chk_Biztalk_Send.Checked == true)
                        cmd_Katalk_Send_Click(null, null);

                    //=====
                    cmd_Search_Click(null, null);

                    //=====
                    SplashScreenManager.CloseForm(false);
                    Cursor.Current = Cursors.Default; Application.DoEvents();

                    //XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //txt_B_REF_No.Focus();

                }
                dt_1.Dispose();
            }

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
        }

        private void saveDocument_Image(string sB_REF_No)
        {
            //=====
            string sDocument_Dir, sSourceFile, sDestFile, sResult;
            string sCIPL_DIR = "", sCustoms_DIR = "", s_New_CIPL_File_Name = "", s_New_Customs_No_File_Name = "";
            string sInbound_Doc_DIR = "", sInbound_Doc2_DIR = "", s_New_Inbound_Doc_File_Name = "", s_New_Inbound_Doc2_File_Name = "";
            int iFile_Number;

            //=====
            sDocument_Dir = sDocument_Path + dtm_Port_1_ETA.Text.Replace("-", "").Replace("_", "");

            if (File.Exists(sDocument_Dir) == false) Directory.CreateDirectory(sDocument_Dir);

            //===== CI/PL Image 저장
            if (txt_CIPL_F_Name.Text.Trim() != "")
            {
                sCIPL_DIR = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_CIPL_File_Name = "CP_" + txt_CIPL_F_Name.Text.Trim();
                sSourceFile = txt_CIPL_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_CIPL_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while(File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CP_" + iFile_Number.ToString() + txt_CIPL_F_Name.Text.Trim();
                    s_New_CIPL_File_Name = "CP_" + iFile_Number.ToString() + txt_CIPL_F_Name.Text.Trim();
                    iFile_Number++;
                }

                Console.WriteLine("sSourceFile = " + sSourceFile);
                Console.WriteLine("sDestFile = " + sDestFile);
                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking CIPL
                sResult = f_om_booking.update_Booking_CIPL(sB_REF_No, sCIPL_DIR, s_New_CIPL_File_Name);
            }

            //===== 수입면장 Image 저장
            if (txt_Customs_F_Name.Text.Trim() != "")
            {
                sCustoms_DIR = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_Customs_No_File_Name = "CU_" + txt_Customs_F_Name.Text.Trim();
                sSourceFile = txt_Customs_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_Customs_No_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "CU_" + iFile_Number.ToString() + txt_Customs_F_Name.Text.Trim();
                    s_New_Customs_No_File_Name = "CU_" + iFile_Number.ToString() + txt_Customs_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking Customs
                sResult = f_om_booking.update_Booking_Customs(sB_REF_No, sCustoms_DIR, s_New_Customs_No_File_Name);
            }

            //===== DO Image 저장
            if (txt_Inbound_Doc_F_Name.Text.Trim() != "")
            {
                sInbound_Doc_DIR = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_Inbound_Doc_File_Name = "DO_" + txt_Inbound_Doc_F_Name.Text.Trim();
                sSourceFile = txt_Inbound_Doc_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_Inbound_Doc_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "DO_" + iFile_Number.ToString() + txt_Inbound_Doc_F_Name.Text.Trim();
                    s_New_Inbound_Doc_File_Name = "DO_" + iFile_Number.ToString() + txt_Inbound_Doc_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking Customs
                sResult = f_om_booking.update_Booking_Inbound_Doc(sB_REF_No, sInbound_Doc_DIR, s_New_Inbound_Doc_File_Name);
            }

            //===== IMPORT PERMIT Image 저장
            if (txt_Inbound_Doc2_F_Name.Text.Trim() != "")
            {
                sInbound_Doc2_DIR = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                s_New_Inbound_Doc2_File_Name = "IP_" + txt_Inbound_Doc2_F_Name.Text.Trim();
                sSourceFile = txt_Inbound_Doc2_File.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + s_New_Inbound_Doc2_File_Name;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "IP_" + iFile_Number.ToString() + txt_Inbound_Doc2_F_Name.Text.Trim();
                    s_New_Inbound_Doc2_File_Name = "IP_" + iFile_Number.ToString() + txt_Inbound_Doc2_F_Name.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);

                //===== Save Booking Customs
                sResult = f_om_booking.update_Booking_Inbound_Doc2(sB_REF_No, sInbound_Doc2_DIR, s_New_Inbound_Doc2_File_Name);
            }

        }

        private void save_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sResult = null;
            string sCustoms_Check, sCustoms_COMP, sCustoms_ACT;
            string sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT;
            string sInsu_Check, sInsu_COMP, sInsu_ACT;
            string sDoc_Check, sDoc_ACT;
            string sPacking_Check, sPacking_COMP, sPacking_ACT;
            string sCFS_Check, sCFS_COMP, sCFS_ACT;

            string sMail_0_check, sMail_0_Send_DT, sMail_0_ACT;
            string sMail_1_Check, sMail_1_Send_DT, sMail_1_ACT;
            string sMail_2_Check, sMail_2_Send_DT, sMail_2_ACT;
            string sMail_3_Check, sMail_3_Send_DT, sMail_3_ACT;
            string sMail_4_Check, sMail_4_Send_DT, sMail_4_ACT;

            //=====
            if (chk_Customs.Checked == true)
            {
                sCustoms_Check = "Y"; sCustoms_COMP = txt_Customs.Text.Trim();
                if (cmd_Customs.Text == "Action")
                    sCustoms_ACT = "";
                else
                    sCustoms_ACT = "Y";
            }
            else
            {
                sCustoms_Check = ""; sCustoms_COMP = txt_Customs.Text.Trim(); sCustoms_ACT = "";
            }

            //=====
            if (chk_Truck_Arrangement.Checked == true)
            {
                sTruck_Arrangement_Check = "Y"; sTruck_Arrangement_COMP = txt_Truck_Arrangement.Text.Trim();
                if (cmd_Truck_Arrangement.Text == "Action")
                    sTruck_Arrangement_ACT = "";
                else
                    sTruck_Arrangement_ACT = "Y";
            }
            else
            {
                sTruck_Arrangement_Check = ""; sTruck_Arrangement_COMP = txt_Truck_Arrangement.Text.Trim(); sTruck_Arrangement_ACT = "";
            }

            //=====
            if (chk_Insu.Checked == true)
            {
                sInsu_Check = "Y"; sInsu_COMP = txt_Insu.Text.Trim();
                if (cmd_Insu.Text == "Action")
                    sInsu_ACT = "";
                else
                    sInsu_ACT = "Y";
            }
            else
            {
                sInsu_Check = ""; sInsu_COMP = txt_Insu.Text.Trim(); sInsu_ACT = "";
            }

            //=====
            if (chk_Doc.Checked == true)
            {
                sDoc_Check = "Y";
                if (cmd_Doc.Text == "Action")
                    sDoc_ACT = "";
                else
                    sDoc_ACT = "Y";
            }
            else
            {
                sDoc_Check = ""; sDoc_ACT = "";
            }

            //=====
            if (chk_Packing.Checked == true)
            {
                sPacking_Check = "Y"; sPacking_COMP = txt_Packing.Text.Trim();
                if (cmd_Packing.Text == "Action")
                    sPacking_ACT = "";
                else
                    sPacking_ACT = "Y";
            }
            else
            {
                sPacking_Check = ""; sPacking_COMP = txt_Packing.Text.Trim(); sPacking_ACT = "";
            }

            //=====
            if (chk_CFS.Checked == true)
            {
                sCFS_Check = "Y"; sCFS_COMP = txt_CFS.Text.Trim();
                if (cmd_CFS.Text == "Action")
                    sCFS_ACT = "";
                else
                    sCFS_ACT = "Y";
            }
            else
            {
                sCFS_Check = ""; sCFS_COMP = txt_CFS.Text.Trim(); sCFS_ACT = "";
            }

            //=====
            if (chk_Mail_0.Checked == true)
            {
                sMail_0_check = "Y"; sMail_0_Send_DT = txt_Mail_0.Text.Trim();
                if (cmd_Mail_0.Text == "Action")
                    sMail_0_ACT = "";
                else
                    sMail_0_ACT = "Y";
            }
            else
            {
                sMail_0_check = ""; sMail_0_Send_DT = ""; sMail_0_ACT = "";
            }

            //=====
            if (chk_Mail_1.Checked == true)
            {
                sMail_1_Check = "Y"; sMail_1_Send_DT = txt_Mail_1.Text.Trim();
                if (cmd_Mail_1.Text == "Action")
                    sMail_1_ACT = "";
                else
                    sMail_1_ACT = "Y";
            }
            else
            {
                sMail_1_Check = ""; sMail_1_Send_DT = ""; sMail_1_ACT = "";
            }

            //=====
            if (chk_Mail_2.Checked == true)
            {
                sMail_2_Check = "Y"; sMail_2_Send_DT = txt_Mail_2.Text.Trim();
                if (cmd_Mail_2.Text == "Action")
                    sMail_2_ACT = "";
                else
                    sMail_2_ACT = "Y";
            }
            else
            {
                sMail_2_Check = ""; sMail_2_Send_DT = ""; sMail_2_ACT = "";
            }

            //=====
            if (chk_Mail_3.Checked == true)
            {
                sMail_3_Check = "Y"; sMail_3_Send_DT = txt_Mail_3.Text.Trim();
                if (cmd_Mail_3.Text == "Action")
                    sMail_3_ACT = "";
                else
                    sMail_3_ACT = "Y";
            }
            else
            {
                sMail_3_Check = ""; sMail_3_Send_DT = ""; sMail_3_ACT = "";
            }

            //=====
            if (chk_Mail_4.Checked == true)
            {
                sMail_4_Check = "Y"; sMail_4_Send_DT = txt_Mail_4.Text.Trim();
                if (cmd_Mail_4.Text == "Action")
                    sMail_4_ACT = "";
                else
                    sMail_4_ACT = "Y";
            }
            else
            {
                sMail_4_Check = ""; sMail_4_Send_DT = ""; sMail_4_ACT = "";
            }
            
            //=====
            dr_1 = f_om_job_check.get_Job_Check(sArg_B_REF_No, sArg_CUST_ID);
            if (dr_1.HasRows)
            {
                //===== Update
                sResult = f_om_job_check.update_Job_Check(sArg_B_REF_No,            sArg_CUST_ID,
                                                          sCustoms_Check,           sCustoms_COMP,           sCustoms_ACT,
                                                          sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT,
                                                          sInsu_Check,              sInsu_COMP,              sInsu_ACT,
                                                          sDoc_Check,               sDoc_ACT,
                                                          sPacking_Check,           sPacking_COMP,           sPacking_ACT,
                                                          sCFS_Check,               sCFS_COMP,               sCFS_ACT,
                                                          sMail_0_check,            sMail_0_Send_DT,         sMail_0_ACT,
                                                          sMail_1_Check,            sMail_1_Send_DT,         sMail_1_ACT,
                                                          sMail_2_Check,            sMail_2_Send_DT,         sMail_2_ACT,
                                                          sMail_3_Check,            sMail_3_Send_DT,         sMail_3_ACT,
                                                          sMail_4_Check,            sMail_4_Send_DT,         sMail_4_ACT
                                                          );
            }
            else
            {
                //===== Insert
                sResult = f_om_job_check.insert_Job_Check(sArg_B_REF_No,            sArg_CUST_ID, 
                                                          sCustoms_Check,           sCustoms_COMP,           sCustoms_ACT,
                                                          sTruck_Arrangement_Check, sTruck_Arrangement_COMP, sTruck_Arrangement_ACT,
                                                          sInsu_Check,              sInsu_COMP,              sInsu_ACT,
                                                          sDoc_Check,               sDoc_ACT,
                                                          sPacking_Check,           sPacking_COMP,           sPacking_ACT,
                                                          sCFS_Check,               sCFS_COMP,               sCFS_ACT,
                                                          sMail_0_check, "", "",
                                                          sMail_1_Check, "", "",
                                                          sMail_2_Check, "", "",
                                                          sMail_3_Check, "", "",
                                                          sMail_4_Check, "", "" 
                                                          );
            }
            dr_1.Close();

        }        

        private void txt_PKG_QTY_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_PKG_QTY.Text.Trim() != "")
            {
                //txt_PKG_QTY.Text = txt_PKG_QTY.Text.Trim().Replace(",", "");
                txt_PKG_QTY.Text = string.Format("{0:#,###}", double.Parse(txt_PKG_QTY.Text.Trim()));
            }
        }

        private void txt_G_WT_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_G_WT.Text.Trim() != "")
            {
                //txt_G_WT.Text = txt_G_WT.Text.Trim().Replace(",", "");
                txt_G_WT.Text = string.Format("{0:#,###.###}", double.Parse(txt_G_WT.Text.Trim()));
            }
        }

        private void txt_Dimension_Leave(object sender, EventArgs e)
        {
            //=====
            Double DTemp;

            //=====
            if (txt_Dimension.Text.Trim() != "")
            {
                if (cbo_Ship_Method.Text == "AIR")
                {
                    txt_Dimension.Text = string.Format("{0:#,##0.##}", double.Parse(txt_Dimension.Text.Trim()));
                    DTemp = Convert.ToDouble(txt_Dimension.Text) * 167;
                    txt_C_WT.Text = string.Format("{0:#,##0.##}", DTemp);
                }
                else
                {
                    txt_Dimension.Text = string.Format("{0:#,##0.###}", double.Parse(txt_Dimension.Text.Trim()));
                }
            }
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            popupMenu1.ShowPopup(Control.MousePosition);
        }

        public void frmBooking_Clear()
        {
            //=====
            cmd_Caution.Visible = false;

            //=====
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            //txt_MBL_No.Text = "";
            cbo_MBL_No.Text = "";
            cbo_MBL_No.Properties.Items.Clear();
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();
            pop_PIC_ID.Text = "";
            txt_PIC_Name.Text = "";
            txt_Cust_TEL.Text = "";
            txt_Cust_FAX.Text = "";
            txt_Cust_EMail.Text = "";
            txt_PO_No.Text = "";
            pop_POL.Text = "";
            txt_POL_Name.Text = "";
            txt_Vessel.Text = "";
            txt_Voyage.Text = "";
            pop_POD.Text = "";
            txt_POD_Name.Text = "";
            pop_Dli_Port_Code.Text = "";
            txt_Dli_Port_Name.Text = "";
            dtm_Dli_ETA.Text = "";
            cbo_Fcl_Lcl.Text = "";
            pop_Carr.Text = "";
            txt_Carr_Name.Text = "";
            pop_CoLoad.Text = "";
            txt_CoLoad_Name.Text = "";
            pop_POD_Agent.Text = "";
            txt_Agent_POD_Name.Text = "";

            cbo_Ship_Method.Text = "OCEAN";
            cbo_Ship_Type.Text = "INBOUND";
            cbo_Term.Text = "CFR / PREPAID";

            pop_Item.Text = "";
            txt_Item_Name.Text = "";
            txt_Booking_No.Text = "";
            cbo_Term.Text = "";
            txt_PKG_QTY.Text = "";
            txt_G_WT.Text = "";
            txt_Dimension.Text = "";
            txt_CNTR_QTY.Text = "";

            rad_FCL.Checked = true;
            rad_LCL.Checked = false;
            chk_Switch_BL.Checked = false;
            cbo_CargoType.Text = "CY/CY";

            txt_CNTR_Seal_No.Text = "";
            dtm_Cargo_C_TM.Text = "";
            txt_Cargo_Close_Time.Text = "";
            dtm_DOCU_C_TM.Text = "";
            txt_Doc_Close_Time.Text = "";
            dtm_Pickup_TM.Text = "";
            txt_Pickup_Time.Text = "";

            pop_Shipper_ID.Text = "";
            txt_Shipper_Name.Text = "";

            pop_UP.Text = "";
            txt_Up_Name.Text = "";
            pop_Down.Text = "";
            txt_Down_Name.Text = "";
            txt_Place_Seq.Text = "";
            txt_Place_TEL.Text = "";
            txt_Place_PIC.Text = "";
            txt_Place_Addr.Text = "";

            //===== 2016-08-05 반입지 추가
            txt_Bring_Seq.Text = "";
            txt_Bring_TEL.Text = "";
            txt_Bring_PIC.Text = "";
            txt_Bring_Addr.Text = "";

            pop_Truck.Text = "";
            txt_Truck_Name.Text = "";
            pop_Truck_PIC_ID.Text = "";
            txt_Truck_PIC_Name.Text = "";
            txt_Truck_PIC_Email.Text = "";
            txt_Truck_Order_Send_Date.Text = "";

            pop_Clearance.Text = "";
            txt_Clearance_Name.Text = "";
            pop_Insurance.Text = "";
            txt_Insurance_Name.Text = "";

            pop_Port_1_From.Text = "";
            txt_Port_1_From_Name.Text = "";
            pop_Port_1_To.Text = "";
            txt_Port_1_To_Name.Text = "";
            dtm_Port_1_ETD.Text = "";
            dtm_Port_1_ETA.Text = "";
            txt_Port_1_FLTNo.Text = "";
            txt_Port_1_ETD_Time.Text = "";
            txt_Port_1_ETA_Time.Text = "";
            
            pop_Port_2_From.Text = "";
            txt_Port_2_From_Name.Text = "";
            pop_Port_2_To.Text = "";
            txt_Port_2_To_Name.Text = "";
            dtm_Port_2_ETD.Text = "";
            dtm_Port_2_ETA.Text = "";
            txt_Port_2_FLTNo.Text = "";
            txt_Port_2_ETD_Time.Text = "";
            txt_Port_2_ETA_Time.Text = "";

            pop_Port_3_From.Text = "";
            txt_Port_3_From_Name.Text = "";
            pop_Port_3_To.Text = "";
            txt_Port_3_To_Name.Text = "";
            dtm_Port_3_ETD.Text = "";
            dtm_Port_3_ETA.Text = "";
            txt_Port_3_FLTNo.Text = "";
            txt_Port_3_ETD_Time.Text = "";
            txt_Port_3_ETA_Time.Text = "";

            pop_Final_D.Text = "";
            txt_Final_D_Name.Text = "";

            cbo_CNTR.Text = ""; cbo_CNT.Text = "";

            pop_FM_Sales.Text = "";
            txt_FM_Sales_Name.Text = "";
            pop_FM_CS.Text = "";
            txt_FM_CS_Name.Text = "";
            pop_FM_OP.Text = "";
            txt_FM_OP_Name.Text = "";

            rad_Unlock.Checked = true;
            rad_Lock.Checked = false;

            mom_Remark.Text = "";
            //txt_Remark_1.Text = "";
            //txt_Remark_2.Text = "";
            //txt_Remark_3.Text = "";
            //txt_Remark_4.Text = "";
            //txt_Remark_5.Text = "";

            //pop_FR_Code.Text = "";
            //txt_FR_Name.Text = "";
            //txt_DC.Text = "";
            //cbo_CURR.Text = "KRW";
            //txt_CWT.Text = "";
            //txt_Rate.Text = "";
            //txt_Charge.Text = "";
            //pop_FR_CUST.Text = "";
            //txt_FR_Cust_Name.Text = "";
            
            txt_WriteBy.Text = "";
            txt_Profit.Text = "";

            // 2016 - 06 - 23 Sales Number Clear
            txt_Sales_No.Text = "";
            
            pnl_Reason.Visible = false;
            pnl_Add_CNTR.Visible = false;
            cmd_REASON_Exist.Visible = false;          

            //=====
            txt_J_B_REF_No.Text = "";
            txt_J_CUST_ID.Text = "";
            txt_J_CUST_Name.Text = "";

            // 2016-06-08 김도연 
            pop_Cnee.Text = ""; txt_Inv_Number.Text = ""; txt_Work_1.Text = ""; txt_Work_2.Text = ""; txt_Work_3.Text = "";

            // 2016-06-20 김도연
            txt_C_Agent_1.Text = ""; txt_C_Agent_2.Text = ""; txt_C_Agent_3.Text = ""; txt_C_Agent_4.Text = ""; txt_C_Agent_5.Text = "";

            chk_Direct_BL.Checked = false;
            chk_DG_Cargo.Checked = false;

            txt_Booking_DT.Text = "";

            //===== Back Office Data            
            chk_Back_Office_Input.Checked = false;
            txt_Target_Copy_Bl_No.Text = "";


            //====== 이미지 업로드 초기화
            panel_File_List.Enabled = false;

            txt_CIPL_File.Text = "";          
            txt_CIPL_F_Name.Text = "";
            txt_Customs_File.Text = "";          
            txt_Customs_F_Name.Text = "";
            txt_Inbound_Doc_File.Text = "";           
            txt_Inbound_Doc_F_Name.Text = "";
            txt_Inbound_Doc2_File.Text = "";          
            txt_Inbound_Doc2_F_Name.Text = "";

            if (Server_listView_CIPL.Items.Count > 0)
                Server_listView_CIPL.Items.RemoveAt(0);
            if (Server_listView_Customs.Items.Count > 0)
                Server_listView_Customs.Items.RemoveAt(0);
            if (Server_listView_Inbound_Doc.Items.Count > 0)
                Server_listView_Inbound_Doc.Items.RemoveAt(0);
            if (Server_listView_Inbound_Doc2.Items.Count > 0)
                Server_listView_Inbound_Doc2.Items.RemoveAt(0);
                      
            //=====
            Application.DoEvents();
        }

        private void clear_Job_Process_Check()
        {
            //=====
            chk_Customs.Checked = true;
            txt_Customs.Text = "";
            cmd_Customs.Text = "Action";
            cmd_Customs.Image = OMS.Properties.Resources.red_ball;

            chk_Truck_Arrangement.Checked = true;
            txt_Truck_Arrangement.Text = "";
            cmd_Truck_Arrangement.Text = "Action";
            cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;

            chk_Insu.Checked = true;
            txt_Insu.Text = "";
            cmd_Insu.Text = "Action";
            cmd_Insu.Image = OMS.Properties.Resources.red_ball;

            chk_Doc.Checked = true;
            cmd_Doc.Text = "Action";
            cmd_Doc.Image = OMS.Properties.Resources.red_ball;

            chk_Packing.Checked = true;
            txt_Packing.Text = "";
            cmd_Packing.Text = "Action";
            cmd_Packing.Image = OMS.Properties.Resources.red_ball;

            chk_CFS.Checked = true;
            txt_CFS.Text = "";
            cmd_CFS.Text = "Action";
            cmd_CFS.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_1.Checked = true;
            txt_Mail_1.Text = "";
            cmd_Mail_1.Text = "Action";
            cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_2.Checked = true;
            txt_Mail_2.Text = "";
            cmd_Mail_2.Text = "Action";
            cmd_Mail_2.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_3.Checked = true;
            txt_Mail_3.Text = "";
            cmd_Mail_3.Text = "Action";
            cmd_Mail_3.Image = OMS.Properties.Resources.red_ball;

            chk_Mail_4.Checked = true;
            txt_Mail_4.Text = "";
            cmd_Mail_4.Text = "Action";
            cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            string sShip_Method_Name = null;
            string sShip_Type_Name = null;
            string sClose_Flag = null;
            string sReason_Exist = null;
            string sTemp = "";
            string sBuying = "", sSelling = "";
            string sNew_NOMI = "";
            string sShip_Fcl_Lcl_Name = "";
            SqlDataReader dr_master_list = null;
           

            //===== Form Clear
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            frmBooking_Clear();

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                //=====
                dt_1 = f_om_booking.NEW_get_Booking(txt_B_REF_No.Text, "S", "I");               
                if (dt_1.Rows.Count > 0)
                {
                    //=====
                    sShip_Method_Name = Common.get_shipMethod_to_Name(dt_1.Rows[0]["SHIP_METHOD"].ToString());
                    sShip_Type_Name = Common.get_shipType_to_Name(dt_1.Rows[0]["SHIP_TYPE"].ToString());
                    sShip_Fcl_Lcl_Name = Common.get_fcllcl_to_Name(dt_1.Rows[0]["FCL_LCL"].ToString());

                    //=====
                    txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();
                    pop_Cust_ID.Text = dt_1.Rows[0]["CUST_ID"].ToString().Trim(); 
                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_NAME"].ToString().Trim();

                    //=====
                    dr_1 = f_co_sop.get_SOP(pop_Cust_ID.Text.Trim());

                    if (dr_1.HasRows)
                    {
                        cmd_Caution.Visible = true;
                    }
                    else
                    {
                        cmd_Caution.Visible = false;
                    }

                    dr_1.Close();

                    //sResult = f_co_cust_5.get_Cust5(pop_Cust_ID.Text);
                    //if (sResult == "Y") cmd_Caution.Visible = true;

                    txt_J_B_REF_No.Text = txt_B_REF_No.Text.Trim();
                    txt_J_CUST_ID.Text = pop_Cust_ID.Text;
                    txt_J_CUST_Name.Text = txt_Cust_Name.Text;

                    //===== Master B/L No 가져오기
                    dr_master_list = f_om_booking.get_Master_Detail(txt_J_B_REF_No.Text.Trim(), "S");
                    if (dr_master_list.HasRows)
                    {
                        while (dr_master_list.Read())
                        {
                            if (dr_master_list["MBL_NO"].ToString().Trim() != null && dr_master_list["MBL_NO"].ToString().Trim() != "")
                            {
                                if (cbo_MBL_No.Text == "") cbo_MBL_No.Text = dr_master_list["MBL_NO"].ToString().Trim();
                                cbo_MBL_No.Properties.Items.Add(dr_master_list["MBL_NO"].ToString().Trim());
                            }
                        }
                    }
                    dr_master_list.Close();
                    cbo_MBL_No.Properties.Items.Add("");

                    cbo_MBL_No_SelectedIndexChanged(null, null);

                    //cbo_MBL_No.Text = dt_1.Rows[0]["MBL_NO"].ToString().Trim();
                    //cbo_HBL_No.Text = dt_1.Rows[0]["HBL_NO"].ToString().Trim();

                    //dt_2 = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim());
                    //if (dt_2.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < dt_2.Rows.Count; i++)
                    //    {
                    //        cbo_HBL_No.Properties.Items.Add(dt_2.Rows[i]["HBL_NO"].ToString().Trim());
                    //    }
                    //    cbo_HBL_No.Text = dt_2.Rows[0]["HBL_NO"].ToString().Trim();
                    //}                   

                    cbo_Ship_Method.Text = sShip_Method_Name;

                    cbo_Ship_Type.Text = sShip_Type_Name;

                    pop_PIC_ID.Text = dt_1.Rows[0]["CUST_PIC_ID"].ToString().Trim();
                    txt_PIC_Name.Text = dt_1.Rows[0]["CUST_PIC_NAME"].ToString().Trim();
                    txt_Cust_TEL.Text = dt_1.Rows[0]["CUST_TEL"].ToString().Trim();
                    txt_Cust_FAX.Text = dt_1.Rows[0]["CUST_FAX"].ToString().Trim();
                    txt_Cust_EMail.Text = dt_1.Rows[0]["CUST_EMAIL"].ToString().Trim();
                    txt_PO_No.Text = dt_1.Rows[0]["PO_NO"].ToString().Trim();

                    //===== Back Office Data 처리 [2018.10.10 김철희]
                    if (dt_1.Rows[0]["BACK_OFFICE"].ToString().Trim() == "Y")
                    {
                        chk_Back_Office_Input.Checked = true;
                    }
                    txt_Target_Copy_Bl_No.Text = dt_1.Rows[0]["HBL_NO_TARGET"].ToString().Trim();

                    //===== 업로드된 파일 정보 표기
                    panel_File_List.Enabled = true;

                    if (dt_1.Rows[0]["CIPL_F_NAME"].ToString().Trim() != "")
                    {
                        string sFile_Name_Temp = dt_1.Rows[0]["CIPL_F_NAME"].ToString().Trim();
                        int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                        switch (sFile_Name_Temp.Substring(iExt_Index))
                        {
                            case ".pdf": { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".PDF": { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".xdw": { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 1); break; }
                            case ".xlsx": { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 2); break; }
                            case ".xls": { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 2); break; }
                            default: { Server_listView_CIPL.Items.Add(sFile_Name_Temp, 3); break; }
                        }
                    }

                    if (dt_1.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim() != "")
                    {
                        string sFile_Name_Temp = dt_1.Rows[0]["CUSTOMS_F_NAME"].ToString().Trim();
                        int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                        switch (sFile_Name_Temp.Substring(iExt_Index))
                        {
                            case ".pdf": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".PDF": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".xdw": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 1); break; }
                            case ".xlsx": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 2); break; }
                            case ".xls": { Server_listView_Customs.Items.Add(sFile_Name_Temp, 2); break; }
                            default: { Server_listView_Customs.Items.Add(sFile_Name_Temp, 3); break; }
                        }
                    }

                    if (dt_1.Rows[0]["INBOUND_DOC_F_NAME"].ToString().Trim() != "")
                    {
                        string sFile_Name_Temp = dt_1.Rows[0]["INBOUND_DOC_F_NAME"].ToString().Trim();
                        int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                        switch (sFile_Name_Temp.Substring(iExt_Index))
                        {
                            case ".pdf": { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".PDF": { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".xdw": { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 1); break; }
                            case ".xlsx": { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 2); break; }
                            case ".xls": { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 2); break; }
                            default: { Server_listView_Inbound_Doc.Items.Add(sFile_Name_Temp, 3); break; }
                        }
                    }

                    if (dt_1.Rows[0]["INBOUND_DOC2_F_NAME"].ToString().Trim() != "")
                    {
                        string sFile_Name_Temp = dt_1.Rows[0]["INBOUND_DOC2_F_NAME"].ToString().Trim();
                        int iExt_Index = sFile_Name_Temp.LastIndexOf(".");
                        switch (sFile_Name_Temp.Substring(iExt_Index))
                        {
                            case ".pdf": { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".PDF": { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 0); break; } //===== PDF 파일이면 체크박스 활성화
                            case ".xdw": { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 1); break; }
                            case ".xlsx": { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 2); break; }
                            case ".xls": { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 2); break; }
                            default: { Server_listView_Inbound_Doc2.Items.Add(sFile_Name_Temp, 3); break; }
                        }
                    }                  
                
                    //=====
                    pop_POL.Text = dt_1.Rows[0]["POL_CODE"].ToString().Trim();
                    txt_POL_Name.Text = dt_1.Rows[0]["POL_NAME"].ToString().Trim();

                    txt_Vessel.Text = dt_1.Rows[0]["VESSEL"].ToString().Trim();
                    txt_Voyage.Text = dt_1.Rows[0]["VOYAGE"].ToString().Trim();
                    pop_POD.Text = dt_1.Rows[0]["POD_CODE"].ToString().Trim();
                    txt_POD_Name.Text = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                    pop_Carr.Text = dt_1.Rows[0]["CARRIER_CODE"].ToString().Trim();
                    txt_Carr_Name.Text = dt_1.Rows[0]["CARRIER_NAME"].ToString().Trim();
                    pop_CoLoad.Text = dt_1.Rows[0]["COLOAD_CODE"].ToString().Trim();
                    txt_CoLoad_Name.Text = dt_1.Rows[0]["COLOAD_NAME"].ToString().Trim();

                    pop_Dli_Port_Code.Text = dt_1.Rows[0]["DELIVERY_PORT_CODE"].ToString().Trim();
                    txt_Dli_Port_Name.Text = dt_1.Rows[0]["DELIVERY_PORT_NAME"].ToString().Trim();
                    dtm_Dli_ETA.Text = dt_1.Rows[0]["DLI_ETA"].ToString().Trim();
                    //=====
                    pop_POL_Agent.Text = dt_1.Rows[0]["AGENT_POL_CODE"].ToString().Trim();
                    txt_Agent_POL_Name.Text = dt_1.Rows[0]["AGENT_POL_NAME"].ToString().Trim();

                    pop_POD_Agent.Text = dt_1.Rows[0]["AGENT_CODE"].ToString().Trim();
                    txt_Agent_POD_Name.Text = dt_1.Rows[0]["AGENT_NAME"].ToString().Trim();
                    
                    //=====
                    pop_Item.Text = dt_1.Rows[0]["ITEM_CODE"].ToString().Trim();
                    txt_Item_Name.Text = dt_1.Rows[0]["ITEM_NAME"].ToString().Trim();
                    txt_Booking_No.Text = dt_1.Rows[0]["BOOKING_NO"].ToString().Trim();

                    cbo_Term.Text = dt_1.Rows[0]["FR_TERM"].ToString().Trim();

                    txt_PKG_QTY.Text = dt_1.Rows[0]["PKG_QTY"].ToString().Trim();
                    if (txt_PKG_QTY.Text.Trim() != "") txt_PKG_QTY.Text = string.Format("{0:#,##0.###}", double.Parse(txt_PKG_QTY.Text.Trim()));

                    cbo_UNIT.Text = dt_1.Rows[0]["PKG_UNIT"].ToString().Trim();

                    txt_G_WT.Text = dt_1.Rows[0]["G_WT"].ToString().Trim();
                    if (txt_G_WT.Text.Trim() != "") txt_G_WT.Text = string.Format("{0:#,##0.###}", double.Parse(txt_G_WT.Text.Trim()));

                    txt_C_WT.Text = dt_1.Rows[0]["C_WT"].ToString().Trim();
                    if (txt_C_WT.Text.Trim() != "") txt_C_WT.Text = string.Format("{0:#,##0.###}", double.Parse(txt_C_WT.Text.Trim()));

                    txt_Dimension.Text = dt_1.Rows[0]["DIMENSION"].ToString().Trim();
                    if (txt_Dimension.Text.Trim() != "") txt_Dimension.Text = string.Format("{0:#,##0.###}", double.Parse(txt_Dimension.Text.Trim()));

                    cbo_Fcl_Lcl.Text = sShip_Fcl_Lcl_Name;                   

                    if (dt_1.Rows[0]["DIRECT_BL"].ToString() == "Y")
                        chk_Direct_BL.Checked = true;
                    else
                        chk_Direct_BL.Checked = false;

                    if (dt_1.Rows[0]["SWITCH_BL"].ToString() == "Y")
                        chk_Switch_BL.Checked = true;
                    else
                        chk_Switch_BL.Checked = false;

                    cbo_CargoType.Text = dt_1.Rows[0]["CARGO_TYPE"].ToString();

                    txt_CNTR_QTY.Text = dt_1.Rows[0]["CNTR_QTY"].ToString().Trim();
                    txt_CNTR_Seal_No.Text = dt_1.Rows[0]["CNTR_SEAL_NO"].ToString().Trim();

                    sTemp = dt_1.Rows[0]["CARGO_C_TM"].ToString().Trim();
                    if (sTemp.ToString() != "")
                    {
                        //=====                            
                        if (sTemp.Length == 12)
                        {
                            txt_Cargo_Close_Time.Text = sTemp.Substring(8, 4);
                            dtm_Cargo_C_TM.Text = sTemp.Substring(0, 8);
                        }

                        if (sTemp.Length <= 8)
                            dtm_Cargo_C_TM.Text = sTemp.Substring(0, sTemp.Length);

                        if (sTemp.Length >= 9 && sTemp.Length <= 11)
                        {
                            txt_Cargo_Close_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                            dtm_Cargo_C_TM.Text = sTemp.Substring(0, 8);
                        }
                    }

                    sTemp = dt_1.Rows[0]["DOCU_C_TM"].ToString().Trim();
                    if (sTemp.ToString() != "")
                    {
                        //=====                            
                        if (sTemp.Length == 12)
                        {
                            txt_Doc_Close_Time.Text = sTemp.Substring(8, 4);
                            dtm_DOCU_C_TM.Text = sTemp.Substring(0, 8);
                        }

                        if (sTemp.Length <= 8)
                            dtm_DOCU_C_TM.Text = sTemp.Substring(0, sTemp.Length);

                        if (sTemp.Length >= 9 && sTemp.Length <= 11)
                        {
                            txt_Doc_Close_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                            dtm_DOCU_C_TM.Text = sTemp.Substring(0, 8);
                        }
                    }

                    sTemp = dt_1.Rows[0]["PICKUP_TM"].ToString().Trim();
                    if (sTemp.ToString() != "")
                    {
                        //=====                            
                        if (sTemp.Length == 12)
                        {
                            txt_Pickup_Time.Text = sTemp.Substring(8, 4);
                            dtm_Pickup_TM.Text = sTemp.Substring(0, 8);
                        }

                        if (sTemp.Length <= 8)
                            dtm_Pickup_TM.Text = sTemp.Substring(0, sTemp.Length);

                        if (sTemp.Length >= 9 && sTemp.Length <= 11)
                        {
                            txt_Pickup_Time.Text = sTemp.Substring(8, sTemp.Length - 8);
                            dtm_Pickup_TM.Text = sTemp.Substring(0, 8);
                        }
                    }

                    pop_Shipper_ID.Text = dt_1.Rows[0]["INBOUND_SHPR_CODE"].ToString().Trim();

                    if(dt_1.Rows[0]["INBOUND_SHPR_NAME"].ToString().Trim()=="1"){
                        chk_hbl.Checked = true;
                    }
                    //txt_Shipper_Name.Text = dt_1.Rows[0]["INBOUND_SHPR_NAME"].ToString().Trim();

                    pop_UP.Text = dt_1.Rows[0]["UP_CODE"].ToString().Trim();
                    txt_Up_Name.Text = dt_1.Rows[0]["UP_PLACE"].ToString().Trim();
                    pop_Down.Text = dt_1.Rows[0]["DOWN_CODE"].ToString().Trim();
                    txt_Down_Name.Text = dt_1.Rows[0]["DOWN_PLACE"].ToString().Trim();
                    txt_Place_Seq.Text = dt_1.Rows[0]["PICKUP_ID"].ToString().Trim();
                    txt_Place_TEL.Text = dt_1.Rows[0]["PICKUP_TEL"].ToString().Trim();
                    txt_Place_PIC.Text = dt_1.Rows[0]["PICKUP_PIC"].ToString().Trim();
                    txt_Place_Addr.Text = dt_1.Rows[0]["PICKUP_PLACE"].ToString().Trim();

                    //===== 2016-08-05 반입지 정보 추가
                    txt_Bring_Seq.Text = dt_1.Rows[0]["BRING_ID"].ToString().Trim();
                    txt_Bring_TEL.Text = dt_1.Rows[0]["BRING_TEL"].ToString().Trim();
                    txt_Bring_PIC.Text = dt_1.Rows[0]["BRING_PIC"].ToString().Trim();
                    txt_Bring_Addr.Text = dt_1.Rows[0]["BRING_PLACE"].ToString().Trim();

                    pop_Port_1_From.Text = dt_1.Rows[0]["PORT_1_D_CODE"].ToString().Trim();
                    txt_Port_1_From_Name.Text = dt_1.Rows[0]["PORT_1_D_NAME"].ToString().Trim();
                    pop_Port_1_To.Text = dt_1.Rows[0]["PORT_1_A_CODE"].ToString().Trim();
                    txt_Port_1_To_Name.Text = dt_1.Rows[0]["PORT_1_A_NAME"].ToString().Trim();
                    dtm_Port_1_ETD.Text = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();
                    dtm_Port_1_ETA.Text = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                    txt_Port_1_FLTNo.Text = dt_1.Rows[0]["FLT_NO_1"].ToString().Trim();

                    sTemp = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_1_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    sTemp = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_1_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    sTemp = dt_1.Rows[0]["PORT_2_ETD_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_2_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    sTemp = dt_1.Rows[0]["PORT_2_ETA_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_2_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    sTemp = dt_1.Rows[0]["PORT_3_ETD_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_3_ETD_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    sTemp = dt_1.Rows[0]["PORT_3_ETA_TIME"].ToString().Trim();
                    if (sTemp.ToString() != "")
                        txt_Port_3_ETA_Time.Text = sTemp.Substring(0, 2) + ":" + sTemp.Substring(2, 2);

                    pop_Port_2_From.Text = dt_1.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                    txt_Port_2_From_Name.Text = dt_1.Rows[0]["PORT_2_D_NAME"].ToString().Trim();
                    pop_Port_2_To.Text = dt_1.Rows[0]["PORT_2_A_CODE"].ToString().Trim();
                    txt_Port_2_To_Name.Text = dt_1.Rows[0]["PORT_2_A_NAME"].ToString().Trim();
                    dtm_Port_2_ETD.Text = dt_1.Rows[0]["PORT_2_ETD"].ToString().Trim();
                    dtm_Port_2_ETA.Text = dt_1.Rows[0]["PORT_2_ETA"].ToString().Trim();
                    txt_Port_2_FLTNo.Text = dt_1.Rows[0]["FLT_NO_2"].ToString().Trim();

                    pop_Port_3_From.Text = dt_1.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                    txt_Port_3_From_Name.Text = dt_1.Rows[0]["PORT_3_D_NAME"].ToString().Trim();
                    pop_Port_3_To.Text = dt_1.Rows[0]["PORT_3_A_CODE"].ToString().Trim();
                    txt_Port_3_To_Name.Text = dt_1.Rows[0]["PORT_3_A_NAME"].ToString().Trim();
                    dtm_Port_3_ETD.Text = dt_1.Rows[0]["PORT_3_ETD"].ToString().Trim();
                    dtm_Port_3_ETA.Text = dt_1.Rows[0]["PORT_3_ETA"].ToString().Trim();
                    txt_Port_3_FLTNo.Text = dt_1.Rows[0]["FLT_NO_3"].ToString().Trim();

                    // 2016 - 07 - 05 김도연 Final Destination 추가
                    pop_Final_D.Text = dt_1.Rows[0]["FINAL_PORT_CODE"].ToString().Trim();
                    txt_Final_D_Name.Text = dt_1.Rows[0]["FINAL_PORT_NAME"].ToString().Trim();

                    pop_FM_Sales.Text = dt_1.Rows[0]["FM_SALES_ID"].ToString().Trim();
                    txt_FM_Sales_Name.Text = dt_1.Rows[0]["FM_SALES_NAME"].ToString().Trim();
                    pop_FM_OP.Text = dt_1.Rows[0]["FM_OP_ID"].ToString().Trim();
                    txt_FM_OP_Name.Text = dt_1.Rows[0]["FM_OP_NAME"].ToString().Trim();
                    pop_FM_CS.Text = dt_1.Rows[0]["FM_CS_ID"].ToString().Trim();
                    txt_FM_CS_Name.Text = dt_1.Rows[0]["FM_CS_NAME"].ToString().Trim();
                    txt_WriteBy.Text = dt_1.Rows[0]["W_ID"].ToString().Trim();
                    txt_Booking_DT.Text = Common.convert_8_DateTime(dt_1.Rows[0]["BOOKING_DT"].ToString().Trim());

                    pop_Truck.Text = dt_1.Rows[0]["TRUCK_ID"].ToString().Trim();
                    txt_Truck_Name.Text = dt_1.Rows[0]["TRUCK_NAME"].ToString().Trim();
                    pop_Truck_PIC_ID.Text = dt_1.Rows[0]["TRUCK_PIC_ID"].ToString().Trim();
                    txt_Truck_PIC_Name.Text = dt_1.Rows[0]["TRUCK_PIC_NAME"].ToString().Trim();
                    txt_Truck_PIC_Email.Text = dt_1.Rows[0]["TRUCK_PIC_MAIL"].ToString().Trim();
                    if (dt_1.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim().Length == 12)
                        txt_Truck_Order_Send_Date.Text = Common.convert_12_DateTime(dt_1.Rows[0]["TRUCK_PICKUP_MAIL_ORDER_TM"].ToString().Trim());
                    else
                        txt_Truck_Order_Send_Date.Text = "";

                    pop_Clearance.Text = dt_1.Rows[0]["CLEARANCE_ID"].ToString().Trim();
                    txt_Clearance_Name.Text = dt_1.Rows[0]["CLEARANCE_NAME"].ToString().Trim();
                    pop_Insurance.Text = dt_1.Rows[0]["INSURANCE_ID"].ToString().Trim();
                    txt_Insurance_Name.Text = dt_1.Rows[0]["INSURANCE_NAME"].ToString().Trim();

                    // 2016 - 06 - 23 김도연 Sales Number 추가
                    txt_Sales_No.Text = dt_1.Rows[0]["SALES_NO"].ToString().Trim();

                    // 2016 - 06 - 28 김도연 D/G Cargo 추가
                    if (dt_1.Rows[0]["DG_CARGO"].ToString() == "Y")
                        chk_DG_Cargo.Checked = true;
                    else
                        chk_DG_Cargo.Checked = false;

                    //===== NEW NOMI
                    sNew_NOMI = dt_1.Rows[0]["NEW_NOMI"].ToString().Trim();
                    if (sNew_NOMI == "Y") chk_New_Nomi.Checked = true;
                    else chk_New_Nomi.Checked = false;


                    sClose_Flag = dt_1.Rows[0]["CLOSE_FLAG"].ToString().Trim();
                    if (sClose_Flag == "Y")
                    {
                        rad_Lock.Checked = true;
                        rad_Unlock.Checked = false;
                    }
                    else
                    {
                        rad_Lock.Checked = false;
                        rad_Unlock.Checked = true;
                    }

                    mom_Remark.Text = dt_1.Rows[0]["REMARK_1"].ToString().Trim();
                    if (dt_1.Rows[0]["REMARK_2"].ToString().Trim() != "")
                        mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_1.Rows[0]["REMARK_2"].ToString().Trim();
                    if (dt_1.Rows[0]["REMARK_3"].ToString().Trim() != "")
                        mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_1.Rows[0]["REMARK_3"].ToString().Trim();
                    if (dt_1.Rows[0]["REMARK_4"].ToString().Trim() != "")
                        mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_1.Rows[0]["REMARK_4"].ToString().Trim();
                    if (dt_1.Rows[0]["REMARK_5"].ToString().Trim() != "")
                        mom_Remark.Text = mom_Remark.Text + "\r\n" + dt_1.Rows[0]["REMARK_5"].ToString().Trim();

                    //txt_Remark_1.Text = dt_1.Rows[0]["REMARK_1"].ToString().Trim();
                    //txt_Remark_2.Text = dt_1.Rows[0]["REMARK_2"].ToString().Trim();
                    //txt_Remark_3.Text = dt_1.Rows[0]["REMARK_3"].ToString().Trim();
                    //txt_Remark_4.Text = dt_1.Rows[0]["REMARK_4"].ToString().Trim();
                    //txt_Remark_5.Text = dt_1.Rows[0]["REMARK_5"].ToString().Trim();

                    dtm_Cargo_C_TM.Text = dtm_Cargo_C_TM.Text.Trim();
                    txt_Cargo_Close_Time.Text = txt_Cargo_Close_Time.Text.Trim();
                    dtm_DOCU_C_TM.Text = dtm_DOCU_C_TM.Text.Trim();
                    txt_Doc_Close_Time.Text = txt_Doc_Close_Time.Text.Trim();
                    dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text.Trim();
                    dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text.Trim();
                    dtm_Pickup_TM.Text = dtm_Pickup_TM.Text.Trim();
                    txt_Pickup_Time.Text = txt_Pickup_Time.Text.Trim();
                    dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text.Trim();
                    dtm_Port_2_ETD.Text = dtm_Port_2_ETD.Text.Trim();
                    dtm_Port_3_ETD.Text = dtm_Port_3_ETD.Text.Trim();
                    txt_Port_1_ETD_Time.Text = txt_Port_1_ETD_Time.Text.Trim();
                    txt_Port_2_ETD_Time.Text = txt_Port_2_ETD_Time.Text.Trim();
                    txt_Port_3_ETD_Time.Text = txt_Port_3_ETD_Time.Text.Trim();
                    dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text.Trim();
                    dtm_Port_2_ETA.Text = dtm_Port_2_ETA.Text.Trim();
                    dtm_Port_3_ETA.Text = dtm_Port_3_ETA.Text.Trim();
                    txt_Port_1_ETA_Time.Text = txt_Port_1_ETA_Time.Text.Trim();
                    txt_Port_2_ETA_Time.Text = txt_Port_2_ETA_Time.Text.Trim();
                    txt_Port_3_ETA_Time.Text = txt_Port_3_ETA_Time.Text.Trim();

                    //txt_Profit.Text = dt_1.Rows[0]["PROFIT"].ToString().Trim();

                    //if (Common.comVarUserID != txt_WriteBy.Text)
                    //{
                    //    if (txt_Profit.Text != "")
                    //        txt_Profit.Text = "******";
                    //}
                    //else
                    //{
                    //    if (txt_Profit.Text != "") txt_Profit.Text = string.Format("{0:#,###}", Convert.ToDouble(txt_Profit.Text));
                    //}

                    //===== 2016-06-03 김도연 Booking Code ( CNEE , P/O Number , Invoice Number )

                    dt_4 = f_om_b_add_customer.get_booking_code(txt_B_REF_No.Text.Trim());
                    if (dt_4.Rows.Count > 0)
                    {
                        pop_Cnee.Text = dt_4.Rows[0]["CNEE_CODE"].ToString();
                        txt_Cnee_Name.Text = dt_4.Rows[0]["CNEE_NAME"].ToString();
                        txt_Inv_Number.Text = dt_4.Rows[0]["INV_NO"].ToString();
                        txt_Work_1.Text = dt_4.Rows[0]["WORK_1"].ToString();
                        txt_Work_2.Text = dt_4.Rows[0]["WORK_2"].ToString();
                        txt_Work_3.Text = dt_4.Rows[0]["WORK_3"].ToString();
                        txt_C_Agent_1.Text = dt_4.Rows[0]["C_AGENT_1"].ToString();
                        txt_C_Agent_2.Text = dt_4.Rows[0]["C_AGENT_2"].ToString();
                        txt_C_Agent_3.Text = dt_4.Rows[0]["C_AGENT_3"].ToString();
                        txt_C_Agent_4.Text = dt_4.Rows[0]["C_AGENT_4"].ToString();
                        txt_C_Agent_5.Text = dt_4.Rows[0]["C_AGENT_5"].ToString();
                    }
                    
                    //===== Dimension 정보 확인
                    dr_1 = f_om_booking_dimension.get_Dimension(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                        cmd_CBM.Text = "[ CBM.. Exist ]";
                    else
                        cmd_CBM.Text = "[ CBM ]";

                    dr_1.Close();

                    //=====
                    sReason_Exist = f_om_booking_modi_reason.get_Booking_Modi_Reason_Count(txt_B_REF_No.Text.Trim().Trim());
                    if (sReason_Exist != "0")
                        cmd_REASON_Exist.Visible = true;
                    else
                        cmd_REASON_Exist.Visible = false;

                    //===== Job Process Check 부분
                    display_Job_Process_Check(txt_B_REF_No.Text.Trim(), pop_Cust_ID.Text);
                    cmd_DB_Sync.Visible = false;
                }
                else
                {
                    //=====
                    XtraMessageBox.Show("Booking Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Cust_ID.Focus();
                }
            }
            else
            {
                //=====
                XtraMessageBox.Show("Booking Referance No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Focus();
            }

            dt_1.Dispose();

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        public void display_Job_Process_Check(string sArg_B_REF_No, string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check, sCustoms_Name, sCustoms_ACT;
            string sTruck_Arrangement_Check, sTruck_Arrangement_Name, sTruck_Arrangement_ACT;
            string sInsu_Check, sInsu_Name, sInsu_ACT;
            string sDoc_Check, sDoc_ACT;
            string sPacking_Check, sPacking_Name, sPacking_ACT;
            string sCFS_Check, sCFS_Name, sCFS_ACT;
            string sMail_0_Check, sMail_0_Send_DT, sMail_0_ACT;
            string sMail_1_Check, sMail_1_Send_DT, sMail_1_ACT;
            string sMail_2_Check, sMail_2_Send_DT, sMail_2_ACT;
            string sMail_3_Check, sMail_3_Send_DT, sMail_3_ACT;
            string sMail_4_Check, sMail_4_Send_DT, sMail_4_ACT;

            //=====
            if (sArg_B_REF_No == "" && sArg_CUST_ID == "") return;

            //=====
            clear_Job_Process_Check();

            //===== 고객 Code 로 만 조회
            dr_1 = f_om_job_check.get_Job_Check(sArg_B_REF_No, sArg_CUST_ID);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sCustoms_Check = dr_1["customs_chk"].ToString().Trim();

                    sCustoms_Name = dr_1["customs_comp"].ToString().Trim();
                    if (sCustoms_Check == "Y")
                    {
                        chk_Customs.Checked = true;
                        txt_Customs.Text = sCustoms_Name;
                    }
                    else
                        chk_Customs.Checked = false;

                    sCustoms_ACT = dr_1["customs_act"].ToString().Trim();
                    if (sCustoms_ACT == "Y")
                    {
                        cmd_Customs.Text = "Done";
                        cmd_Customs.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Customs.Text = "Action";
                        cmd_Customs.Image = OMS.Properties.Resources.red_ball;
                    }

                    //=====
                    sTruck_Arrangement_Check = dr_1["truck_chk"].ToString().Trim();

                    sTruck_Arrangement_Name = dr_1["truck_comp"].ToString().Trim();
                    if (sTruck_Arrangement_Check == "Y")
                    {
                        chk_Truck_Arrangement.Checked = true;
                        txt_Truck_Arrangement.Text = sTruck_Arrangement_Name;
                    }
                    else
                        chk_Truck_Arrangement.Checked = false;

                    sTruck_Arrangement_ACT = dr_1["truck_act"].ToString().Trim();
                    if (sTruck_Arrangement_ACT == "Y")
                    {
                        cmd_Truck_Arrangement.Text = "Done";
                        cmd_Truck_Arrangement.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Truck_Arrangement.Text = "Action";
                        cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Insurance
                    sInsu_Check = dr_1["insu_chk"].ToString().Trim();

                    sInsu_Name = dr_1["insu_comp"].ToString().Trim();
                    if (sInsu_Check == "Y")
                    {
                        chk_Insu.Checked = true;
                        txt_Insu.Text = sInsu_Name;
                    }
                    else
                        chk_Insu.Checked = false;

                    sInsu_ACT = dr_1["insu_act"].ToString().Trim();
                    if (sInsu_ACT == "Y")
                    {
                        cmd_Insu.Text = "Done";
                        cmd_Insu.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Insu.Text = "Action";
                        cmd_Insu.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Document
                    sDoc_Check = dr_1["doc_chk"].ToString().Trim();

                    if (sDoc_Check == "Y")
                        chk_Doc.Checked = true;
                    else
                        chk_Doc.Checked = false;

                    sDoc_ACT = dr_1["doc_act"].ToString().Trim();
                    if (sDoc_ACT == "Y")
                    {
                        cmd_Doc.Text = "Done";
                        cmd_Doc.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Doc.Text = "Action";
                        cmd_Doc.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Packing
                    sPacking_Check = dr_1["packing_chk"].ToString().Trim();

                    sPacking_Name = dr_1["packing_comp"].ToString().Trim();
                    if (sPacking_Check == "Y")
                    {
                        chk_Packing.Checked = true;
                        txt_Packing.Text = sPacking_Name;
                    }
                    else
                        chk_Packing.Checked = false;

                    sPacking_ACT = dr_1["packing_act"].ToString().Trim();
                    if (sPacking_ACT == "Y")
                    {
                        cmd_Packing.Text = "Done";
                        cmd_Packing.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Packing.Text = "Action";
                        cmd_Packing.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== CFS
                    sCFS_Check = dr_1["cfs_chk"].ToString().Trim();

                    sCFS_Name = dr_1["cfs_comp"].ToString().Trim();
                    if (sCFS_Check == "Y")
                    {
                        chk_CFS.Checked = true;
                        txt_CFS.Text = sCFS_Name;
                    }
                    else
                        chk_CFS.Checked = false;

                    sCFS_ACT = dr_1["cfs_act"].ToString().Trim();
                    if (sCFS_ACT == "Y")
                    {
                        cmd_CFS.Text = "Done";
                        cmd_CFS.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_CFS.Text = "Action";
                        cmd_CFS.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 0
                    sMail_0_Check = dr_1["mail_0_chk"].ToString().Trim();

                    sMail_0_Send_DT = dr_1["mail_0_send_dt"].ToString().Trim();
                    if (sMail_0_Check == "Y")
                    {
                        chk_Mail_0.Checked = true;
                        if (sMail_0_Send_DT != "" && sMail_0_Send_DT != null) txt_Mail_0.Text = Common.convert_12_DateTime(sMail_0_Send_DT);
                    }
                    else
                        chk_Mail_0.Checked = false;

                    sMail_0_ACT = dr_1["mail_0_act"].ToString().Trim();
                    if (sMail_0_ACT == "Y")
                    {
                        cmd_Mail_0.Text = "Done";
                        cmd_Mail_0.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_0.Text = "Action";
                        cmd_Mail_0.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 1
                    sMail_1_Check = dr_1["mail_1_chk"].ToString().Trim();

                    sMail_1_Send_DT = dr_1["mail_1_send_dt"].ToString().Trim();
                    if (sMail_1_Check == "Y")
                    {
                        chk_Mail_1.Checked = true;
                        if (sMail_1_Send_DT != "" && sMail_1_Send_DT != null) txt_Mail_1.Text = Common.convert_12_DateTime(sMail_1_Send_DT);
                    }
                    else
                        chk_Mail_1.Checked = false;

                    sMail_1_ACT = dr_1["mail_1_act"].ToString().Trim();
                    if (sMail_1_ACT == "Y")
                    {
                        cmd_Mail_1.Text = "Done";
                        cmd_Mail_1.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_1.Text = "Action";
                        cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 2
                    sMail_2_Check = dr_1["mail_2_chk"].ToString().Trim();

                    sMail_2_Send_DT = dr_1["mail_2_send_dt"].ToString().Trim();
                    if (sMail_2_Check == "Y")
                    {
                        chk_Mail_2.Checked = true;
                        if (sMail_2_Send_DT != "" && sMail_2_Send_DT != null) txt_Mail_2.Text = Common.convert_12_DateTime(sMail_2_Send_DT);
                    }
                    else
                        chk_Mail_2.Checked = false;

                    sMail_2_ACT = dr_1["mail_2_act"].ToString().Trim();
                    if (sMail_2_ACT == "Y")
                    {
                        cmd_Mail_2.Text = "Done";
                        cmd_Mail_2.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_2.Text = "Action";
                        cmd_Mail_2.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 3
                    sMail_3_Check = dr_1["mail_3_chk"].ToString().Trim();

                    sMail_3_Send_DT = dr_1["mail_3_send_dt"].ToString().Trim();
                    if (sMail_3_Check == "Y")
                    {
                        chk_Mail_3.Checked = true;
                        if (sMail_3_Send_DT != "" && sMail_3_Send_DT != null) txt_Mail_3.Text = Common.convert_12_DateTime(sMail_3_Send_DT);
                    }
                    else
                        chk_Mail_3.Checked = false;

                    sMail_3_ACT = dr_1["mail_3_act"].ToString().Trim();
                    if (sMail_3_ACT == "Y")
                    {
                        cmd_Mail_3.Text = "Done";
                        cmd_Mail_3.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_3.Text = "Action";
                        cmd_Mail_3.Image = OMS.Properties.Resources.red_ball;
                    }

                    //===== Mail 4
                    sMail_4_Check = dr_1["mail_4_chk"].ToString().Trim();

                    sMail_4_Send_DT = dr_1["mail_4_send_dt"].ToString().Trim();
                    if (sMail_4_Check == "Y")
                    {
                        chk_Mail_4.Checked = true;
                        if (sMail_4_Send_DT != "" && sMail_4_Send_DT != null) txt_Mail_4.Text = Common.convert_12_DateTime(sMail_4_Send_DT);
                    }
                    else
                        chk_Mail_4.Checked = false;

                    sMail_4_ACT = dr_1["mail_4_act"].ToString().Trim();
                    if (sMail_4_ACT == "Y")
                    {
                        cmd_Mail_4.Text = "Done";
                        cmd_Mail_4.Image = OMS.Properties.Resources.blue_ball;
                    }
                    else
                    {
                        cmd_Mail_4.Text = "Action";
                        cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                    }
                }
            }
            dr_1.Close();
            
        }

        private void display_1_Job_Process_Check(string sArg_CUST_ID)
        {
            //=====
            string sCustoms_Check, sCustoms_Name;
            string sTruck_Arrangement_Check, sTruck_Arrangement_Name;
            string sInsu_Check, sInsu_Name;
            string sDoc_Check;
            string sPacking_Check, sPacking_Name;
            string sCFS_Check, sCFS_Name;
            string sMail_1_Check, sMail_2_Check, sMail_3_Check, sMail_4_Check;
            
            //=====
            if (sArg_CUST_ID == "") return;

            //=====
            clear_Job_Process_Check();

            //===== 고객 Code 로 만 조회
            dr_1 = f_co_cust_4.get_CUST_4(sArg_CUST_ID);
            
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //===== Customs
                    sCustoms_Check = dr_1["customs_chk"].ToString().Trim();

                    sCustoms_Name = dr_1["customs_comp"].ToString().Trim();
                    if (sCustoms_Check == "Y")
                    {
                        chk_Customs.Checked = true;
                        txt_Customs.Text = sCustoms_Name;
                    }
                    else
                        chk_Customs.Checked = false;

                    cmd_Customs.Text = "Action";
                    cmd_Customs.Image = OMS.Properties.Resources.red_ball;

                    //===== Truck
                    sTruck_Arrangement_Check = dr_1["truck_chk"].ToString().Trim();

                    sTruck_Arrangement_Name = dr_1["truck_comp"].ToString().Trim();
                    if (sTruck_Arrangement_Check == "Y")
                    {
                        chk_Truck_Arrangement.Checked = true;
                        txt_Truck_Arrangement.Text = sTruck_Arrangement_Name;
                    }
                    else
                        chk_Truck_Arrangement.Checked = false;

                    cmd_Truck_Arrangement.Text = "Action";
                    cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;

                    //===== Insurance
                    sInsu_Check = dr_1["insu_chk"].ToString().Trim();

                    sInsu_Name = dr_1["insu_comp"].ToString().Trim();
                    if (sInsu_Check == "Y")
                    {
                        chk_Insu.Checked = true;
                        txt_Insu.Text = sInsu_Name;
                    }
                    else
                        chk_Insu.Checked = false;

                    cmd_Insu.Text = "Action";
                    cmd_Insu.Image = OMS.Properties.Resources.red_ball;

                    //===== Document
                    sDoc_Check = dr_1["doc_chk"].ToString().Trim();

                    if (sDoc_Check == "Y")
                    {
                        chk_Doc.Checked = true;
                    }
                    else
                        chk_Doc.Checked = false;

                    cmd_Doc.Text = "Action";
                    cmd_Doc.Image = OMS.Properties.Resources.red_ball;

                    //===== Packing
                    sPacking_Check = dr_1["packing_chk"].ToString().Trim();

                    sPacking_Name = dr_1["packing_comp"].ToString().Trim();
                    if (sPacking_Check == "Y")
                    {
                        chk_Packing.Checked = true;
                        txt_Packing.Text = sPacking_Name;
                    }
                    else
                        chk_Packing.Checked = false;

                    cmd_Packing.Text = "Action";
                    cmd_Packing.Image = OMS.Properties.Resources.red_ball;

                    //===== CFS
                    sCFS_Check = dr_1["cfs_chk"].ToString().Trim();

                    sCFS_Name = dr_1["cfs_comp"].ToString().Trim();
                    if (sCFS_Check == "Y")
                    {
                        chk_CFS.Checked = true;
                        txt_CFS.Text = sCFS_Name;
                    }
                    else
                        chk_CFS.Checked = false;

                    cmd_CFS.Text = "Action";
                    cmd_CFS.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 1
                    sMail_1_Check = dr_1["mail_1_chk"].ToString().Trim();
                    if (sMail_1_Check == "Y")
                        chk_Mail_1.Checked = true;
                    else
                        chk_Mail_1.Checked = false;

                    txt_Mail_1.Text = "";
                    cmd_Mail_1.Text = "Action";
                    cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 2
                    sMail_2_Check = dr_1["mail_2_chk"].ToString().Trim();
                    if (sMail_2_Check == "Y")
                        chk_Mail_2.Checked = true;
                    else
                        chk_Mail_2.Checked = false;

                    txt_Mail_2.Text = "";
                    cmd_Mail_2.Text = "Action";
                    cmd_Mail_2.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 3
                    sMail_3_Check = dr_1["mail_3_chk"].ToString().Trim();
                    if (sMail_3_Check == "Y")
                        chk_Mail_3.Checked = true;
                    else
                        chk_Mail_3.Checked = false;

                    txt_Mail_3.Text = "";
                    cmd_Mail_3.Text = "Action";
                    cmd_Mail_3.Image = OMS.Properties.Resources.red_ball;

                    //===== Mail 4
                    sMail_4_Check = dr_1["mail_4_chk"].ToString().Trim();
                    if (sMail_4_Check == "Y")
                        chk_Mail_4.Checked = true;
                    else
                        chk_Mail_4.Checked = false;

                    txt_Mail_4.Text = "";
                    cmd_Mail_4.Text = "Action";
                    cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                }
            }
            dr_1.Close();

        }

        public void cmd_Search_Click()
        {
            //=====
            cmd_Search_Click(null, null);
        }

        private void pop_FR_Code_Properties_Popup(object sender, EventArgs e)
        {
            ////=====
            //string sShip_Method_Code = null;
            //string sShip_Type_Code = null;

            ////=====
            //sShip_Method_Code = Common.get_shipMethod_to_Code(cbo_Ship_Method.Text.Trim());
            //sShip_Type_Code = Common.get_shipType_to_Code(cbo_Ship_Type.Text.Trim());

            //dt_1 = f_co_freight.get_Freight(sShip_Method_Code, sShip_Type_Code);
            //grd_Help1_View.Columns[0].FieldName = "frt_code";
            //grd_Help1_View.Columns[1].FieldName = "frt_name";
            //grd_Help1.DataSource = dt_1;

            //lbl_Title.Text = "[ FREIGHT CODE ]";
            //txt_DESC.Text = "";
            //txt_DESC.Focus();
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ SHPR/CNEE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POL SEA PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POL AIR PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POD SEA PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POD AIR PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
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

        private void pop_FM_OP_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            //dt_1 = f_co_user.Get_USER_1(" '30', '35', '40', '50' ");
            dt_1 = f_co_user.Get_USER();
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
            //dt_1 = f_co_user.Get_USER_1(" '25', '10', '30' ");
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FR_CUST_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer();
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Port_1_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM SEA PORT 1 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM AIR PORT 1 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Port_2_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM SEA PORT 2 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM AIR PORT 2 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Port_3_From_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM SEA PORT 3 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FROM AIR PORT 3 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Port_1_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO SEA PORT 1 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO AIR PORT 1 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Port_2_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO SEA PORT 2 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO AIR PORT 2 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Port_3_To_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO SEA PORT 3 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TO AIR PORT 3 CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Carr_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_customer.get_Customer("CODE", "LINER");
            }
            else
            {
                dt_1 = f_co_customer.get_Customer("CODE", "CARRIER");
            }

            //=====
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ CARRIER/LINER CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Agent_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "AGENT");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ POD AGENT CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Item_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_item.get_Item();
            grd_Help1_View.Columns[0].FieldName = "item_id";
            grd_Help1_View.Columns[1].FieldName = "item_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ ITEM CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        
        private void txt_CODE1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                DataRow[] dr_Imsi = dt_1.Select("FRT_CODE LIKE " + "'%" + txt_DESC.Text.Trim() + "%'");
                if (dr_Imsi.Length > 0)
                {
                    DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                    grd_Help1.DataSource = dt_Imsi;
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch ( sArg_Flag )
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

                case "FIVE":
                    //=====
                    {
                        DataTable dt_Imsi = f_co_shed.get_Full_Shed_Consignee(sArg_Key);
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
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POL AIR PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ POD AIR PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ DELIVERY SEA PORT CODE ]": { pop_Dli_Port_Code.Text = sCode; break; }
                case "[ CARRIER/LINER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ CO-LOAD CODE ]": { pop_CoLoad.Text = sCode; break; }
                case "[ POL AGENT CODE ]": { pop_POL_Agent.Text = sCode; break; }
                case "[ POD AGENT CODE ]": { pop_POD_Agent.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ OP PIC USER CODE ]": { pop_FM_OP.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                case "[ FROM SEA PORT 1 CODE ]": { pop_Port_1_From.Text = sCode; break; }
                case "[ FROM AIR PORT 1 CODE ]": { pop_Port_1_From.Text = sCode; break; }
                case "[ TO SEA PORT 1 CODE ]": { pop_Port_1_To.Text = sCode; break; }
                case "[ TO AIR PORT 1 CODE ]": { pop_Port_1_To.Text = sCode; break; }
                case "[ FROM SEA PORT 2 CODE ]": { pop_Port_2_From.Text = sCode; break; }
                case "[ FROM AIR PORT 2 CODE ]": { pop_Port_2_From.Text = sCode; break; }
                case "[ TO SEA PORT 2 CODE ]": { pop_Port_2_To.Text = sCode; break; }
                case "[ TO AIR PORT 2 CODE ]": { pop_Port_2_To.Text = sCode; break; }
                case "[ FROM SEA PORT 3 CODE ]": { pop_Port_3_From.Text = sCode; break; }
                case "[ FROM AIR PORT 3 CODE ]": { pop_Port_3_From.Text = sCode; break; }
                case "[ TO SEA PORT 3 CODE ]": { pop_Port_3_To.Text = sCode; break; }
                case "[ TO AIR PORT 3 CODE ]": { pop_Port_3_To.Text = sCode; break; }
                // 2016-07-05 Final Destination Add 김도연
                case "[ FINAL DESTINATION CODE ]": { pop_Final_D.Text = sCode; break; }
                case "[ SHED UP CODE ]": { pop_UP.Text = sCode; break; }
                case "[ SHED DOWN CODE ]": { pop_Down.Text = sCode; break; }
                case "[ TRUCKER CODE ]": { pop_Truck.Text = sCode; break; }
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                case "[ CLEARANCE CODE ]": { pop_Clearance.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_PIC_ID.Text = sCode; break; }
                case "[ SHIPPER CODE ]": { pop_Shipper_ID.Text = sCode; break; }
                // 2016-06-07 Booking Add Information 김도연
                case "[ CNEE CODE ]": { pop_Cnee.Text = sCode; break; }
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
            pop_Shipper_ID.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();
            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_Dli_Port_Code.ClosePopup();

            pop_POL_Agent.ClosePopup();

            pop_POD_Agent.ClosePopup();
            pop_Item.ClosePopup();

            pop_Port_1_From.ClosePopup();
            pop_Port_1_To.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_From.ClosePopup();
            pop_Port_3_To.ClosePopup();
            pop_Final_D.ClosePopup();

            pop_FM_Sales.ClosePopup();
            pop_FM_OP.ClosePopup();
            pop_FM_CS.ClosePopup();

            pop_UP.ClosePopup();
            pop_Down.ClosePopup();

            pop_PIC_ID.ClosePopup();

            //===== 2016-06-07 Booking Add Information 김도연
            pop_Cnee.ClosePopup();
            //=====
            dt_1.Dispose();
        }
                             
        private void pop_Help1_Leave(object sender, EventArgs e)
        {
            //=====
            cmd_Close1_Click(null, null);
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help2;
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_OP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_OP.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_Carr_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Carr.Properties.PopupControl = pop_Help2;
        }

        private void pop_Agent_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_Agent.Properties.PopupControl = pop_Help2;
        }

        private void pop_Item_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Item.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_1_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_1_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_1_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_From_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_From.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_2_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_2_To.Properties.PopupControl = pop_Help1;
        }

        private void pop_Port_3_To_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Port_3_To.Properties.PopupControl = pop_Help1;
        }

        private void cmd_Make_PDF_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
                make_Print_PDF("PDF");
            else
                make_AIR_Print_PDF("PDF");
        }

        private void make_AIR_Print_PDF(string sFlag)
        {
            //=====
            string sCode, sCode_Name, sBuying, sSelling, sUnit, sB_Currency, sS_Currency;
            string sM_Unit, sHori, sVert, sHigh, sQty, sCBM, sCBM_Hap;
            string sTemp = null;

            //=====
            BookingNote_AIR rp = new BookingNote_AIR();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====
            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();

            rp.xr_CUST_Name.Text = "";
            if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text =  pop_Cust_ID.Text + "/ " + txt_Cust_Name.Text.Trim();

            rp.xr_Ship_Method.Text = cbo_Ship_Method.Text.Trim();
            rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();
            rp.xr_Ship_Type.Text = cbo_Ship_Type.Text.Trim();
            rp.xr_CUST_Tel.Text = txt_Cust_TEL.Text.Trim();
            rp.xr_cust_fax.Text = txt_Cust_FAX.Text.Trim();
            rp.xr_cust_email.Text = txt_Cust_EMail.Text.Trim();
            rp.xr_fm_sales_name.Text = txt_FM_Sales_Name.Text.Trim();
            rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            rp.xr_fm_op_name.Text = txt_FM_OP_Name.Text.Trim();

            rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
            rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();

            rp.xr_pkg_qty.Text = "";
            if (txt_PKG_QTY.Text.Trim() != "") rp.xr_pkg_qty.Text = txt_PKG_QTY.Text.Trim() + cbo_UNIT.Text.Trim();

            if (txt_G_WT.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_G_WT.Text.Trim() + " KGS";
                else
                    rp.xr_pkg_qty.Text = txt_G_WT.Text.Trim() + " KGS";
            }

            rp.xr_Charger.Text = "";
            if (txt_C_WT.Text.Trim() != "") rp.xr_Charger.Text = txt_C_WT.Text.Trim();

            if (txt_Dimension.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_Dimension.Text.Trim() + " CBM";
                else
                    rp.xr_pkg_qty.Text = txt_Dimension.Text.Trim() + " CBM";
            }

            //if (txt_PKG_QTY.Text.Trim() != "")
            //{
            //    rp.xr_pkg_qty.Text = txt_PKG_QTY.Text.Trim() + " CTNS";
            //}
            //else
            //{
            //    rp.xr_pkg_qty.Text = "";
            //}

            //if (txt_G_WT.Text.Trim() != "")
            //{
            //    rp.xr_g_wt.Text = txt_G_WT.Text.Trim() + " KGS";
            //}
            //else
            //{
            //    rp.xr_g_wt.Text = "";
            //}

            //if (txt_PKG_QTY.Text.Trim() != "")
            //{
            //    rp.xr_dimension.Text = txt_Dimension.Text.Trim() + " CBM";
            //}
            //else
            //{
            //    rp.xr_dimension.Text = "";
            //}

            rp.xr_carrier_name.Text = txt_Carr_Name.Text.Trim();
            rp.xr_fr_term.Text = cbo_Term.Text.Trim();
            rp.xr_item_name.Text = txt_Item_Name.Text.Trim();

            if (txt_CoLoad_Name.Text.Trim() == "")
                rp.xr_coload_name.Text = "";
            else
                rp.xr_coload_name.Text = pop_CoLoad.Text + "/ " + txt_CoLoad_Name.Text.Trim();

            if (txt_Agent_POD_Name.Text.Trim() == "")
                rp.xr_agent_name.Text = "";
            else
                rp.xr_agent_name.Text = pop_POD_Agent.Text + "/ " + txt_Agent_POD_Name.Text.Trim();

            rp.xr_mbl_no.Text = cbo_MBL_No.Text.Trim();

            if (cbo_HBL_No.Properties.Items.Count > 1)
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim() + " 외 " + (cbo_HBL_No.Properties.Items.Count - 1).ToString() + "건";
            }
            else
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim();
            }

            rp.xr_port_1_d_name.Text = pop_Port_1_From.Text.Trim();
            rp.xr_port_1_a_name.Text = pop_Port_1_To.Text.Trim();

            // 2016 - 07 - 04 PORT 1 FLT NO
            if (txt_Port_1_FLTNo.Text.Trim() != "")
                rp.xr_port_1_flt_no.Text = txt_Port_1_FLTNo.Text.Trim();
            else
                rp.xr_port_1_flt_no.Text = "";

            if (dtm_Port_1_ETD.Text.Trim() != "")
            {
                if (dtm_Port_1_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim() + " " + txt_Port_1_ETD_Time.Text.Trim();
            }

            if (dtm_Port_1_ETA.Text.Trim() != "")
            {
                if (dtm_Port_1_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim() + " " + txt_Port_1_ETA_Time.Text.Trim();
            }

            rp.xr_port_2_d_name.Text = pop_Port_2_From.Text.Trim();
            rp.xr_port_2_a_name.Text = pop_Port_2_To.Text.Trim();

            // 2016 - 07 - 04 PORT 2 FLT NO
            if (txt_Port_2_FLTNo.Text.Trim() != "")
                rp.xr_port_2_flt_no.Text = txt_Port_2_FLTNo.Text.Trim();
            else
                rp.xr_port_2_flt_no.Text = "";

            if (dtm_Port_2_ETD.Text.Trim() != "")
            {
                if (dtm_Port_2_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim() + " " + txt_Port_2_ETD_Time.Text.Trim();
            }

            if (dtm_Port_2_ETA.Text.Trim() != "")
            {
                if (dtm_Port_2_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim() + " " + txt_Port_2_ETA_Time.Text.Trim();
            }

            rp.xr_port_3_d_name.Text = pop_Port_3_From.Text.Trim();
            rp.xr_port_3_a_name.Text = pop_Port_3_To.Text.Trim();

            // 2016 - 07 - 04 PORT 3 FLT NO
            if (txt_Port_3_FLTNo.Text.Trim() != "")
                rp.xr_port_3_flt_no.Text = txt_Port_3_FLTNo.Text.Trim();
            else
                rp.xr_port_3_flt_no.Text = "";

            if (dtm_Port_3_ETD.Text.Trim() != "")
            {
                if (dtm_Port_3_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim() + " " + txt_Port_3_ETD_Time.Text.Trim();
            }

            if (dtm_Port_3_ETA.Text.Trim() != "")
            {
                if (dtm_Port_3_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim() + " " + txt_Port_3_ETA_Time.Text.Trim();
            }

            // 2016 - 07 - 05 김도연 Final Destination 추가
            if (txt_Final_D_Name.Text.Trim() != "")
                rp.xr_Final_Name.Text = txt_Final_D_Name.Text.Trim();
            else
                rp.xr_Final_Name.Text = "";

            rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim();
            rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim() + " " + txt_Doc_Close_Time.Text.Trim();

            rp.xr_up_place.Text = "";
            if (txt_Up_Name.Text.Trim() != "") rp.xr_up_place.Text = txt_Up_Name.Text.Trim();

            rp.xr_down_place.Text = "";
            if (txt_Down_Name.Text.Trim() != "") rp.xr_down_place.Text = txt_Down_Name.Text.Trim();


            rp.xr_pickup_tm.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
            rp.xr_pickup_tel.Text = txt_Place_TEL.Text.Trim();
            rp.xr_pickup_pic.Text = txt_Place_PIC.Text.Trim();
            rp.xr_pickup_place.Text = txt_Place_Addr.Text.Trim();

            //===== 2016-08-08 반입지 추가
            rp.xr_bring_pic.Text = txt_Bring_PIC.Text.Trim();
            rp.xr_bring_tel.Text = txt_Bring_TEL.Text.Trim();
            rp.xr_bring_place.Text = txt_Bring_Addr.Text.Trim();

            rp.xr_Truck_Name.Text = txt_Truck_Name.Text.Trim();
            rp.xr_Clearance.Text = txt_Clearance_Name.Text.Trim();
            rp.xr_Insurance.Text = txt_Insurance_Name.Text.Trim();

            rp.xr_Direct_BL.Text = "";
            if (chk_Direct_BL.Checked == true)
                rp.xr_Direct_BL.Text = "DIRECT B/L";

            // 2016- 06 - 28
            rp.xr_DG_Cargo.Text = "";
            if (chk_DG_Cargo.Checked == true)
                rp.xr_DG_Cargo.Text = "Dangerous Goods Cargo";


            //=====
            rp.xr_AFRT_B.Text = ""; rp.xr_AFRT_S.Text = ""; rp.xr_FSC_B.Text = ""; rp.xr_FSC_S.Text = ""; rp.xr_Trucking_B.Text = ""; rp.xr_Trucking_S.Text = "";
            rp.xr_Custom_B.Text = ""; rp.xr_Custom_S.Text = ""; rp.xr_Insu_B.Text = ""; rp.xr_Insu_S.Text = ""; rp.xr_Packing_B.Text = ""; rp.xr_Packing_S.Text = ""; rp.xr_ETC.Text = "";
            rp.xr_HAND_B.Text = ""; rp.xr_HAND_S.Text = ""; rp.xr_Port_B.Text = ""; rp.xr_Port_S.Text = "";

            

            //=====
            rp.xr_Remark_1.Text = mom_Remark.Text.Trim();

            //rp.xr_Remark_1.Text = txt_Remark_1.Text.Trim();
            //rp.xr_Remark_2.Text = txt_Remark_2.Text.Trim();
            //rp.xr_Remark_3.Text = txt_Remark_3.Text.Trim();
            //rp.xr_Remark_4.Text = txt_Remark_4.Text.Trim();
            //rp.xr_Remark_5.Text = txt_Remark_5.Text.Trim();

            //===== Dimension 정보
            rp.xr_Dimension_List.Text = "";
            sM_Unit = ""; sUnit = ""; sHori = ""; sVert = ""; sHigh = ""; sQty = ""; sCBM = ""; sCBM_Hap = "0";
            sTemp = "";
            
            dr_1 = f_om_booking_dimension.get_Dimension(txt_B_REF_No.Text.Trim());
            if(dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    sM_Unit = dr_1["unit"].ToString().Trim();
                    sHori = dr_1["horizontal"].ToString().Trim();
                    sVert = dr_1["vertical"].ToString().Trim();
                    sHigh = dr_1["high"].ToString().Trim();
                    sQty = dr_1["qty"].ToString().Trim();
                    sCBM = dr_1["cbm"].ToString().Trim();

                    if (sTemp == "")
                        sTemp = "(" + sM_Unit + ") " + sHori + "x" + sVert + "x" + sHigh + "x" + sQty + "CNT" + " = " + sCBM;
                    else
                        sTemp = sTemp + "\r\n" + "(" + sM_Unit + ") " + sHori + "x" + sVert + "x" + sHigh + "x" + sQty + "CNT" + " = " + sCBM;

                    if (sCBM != "")
                        sCBM_Hap = (double.Parse(sCBM_Hap) + double.Parse(sCBM)).ToString();
                }
                sTemp = sTemp + "\r\n" + "Total CBM : " + (Math.Round(double.Parse(sCBM_Hap) - 0.005, 2)).ToString();
            }
            dr_1.Close();

            rp.xr_Dimension_List.Text = sTemp;

            //=====
            if (sFlag == "PRINT")
                rp.ShowPreview();

            if (sFlag == "PDF")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToPdf(dlg.FileName + ".pdf");
                    Application.DoEvents();
                    XtraMessageBox.Show("PDF File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void make_Print_PDF(string sFlag)
        {
            //=====
            int iCount = 0;
            string sLineFeed = "";
            
            //=====
            string sCode, sCode_Name, sBuying, sSelling, sUnit, sB_Currency, sS_Currency;
            string s_OCF_B_Disp_Hap, s_OCF_S_Disp_Hap, s_Trucking_B_Disp_Hap, s_Trucking_S_Disp_Hap;
            string sTemp = null;

            //=====
            BookingNote_SEA rp = new BookingNote_SEA();
            Booking_CNTR_SEAL_NO cn = new Booking_CNTR_SEAL_NO();
            //Booking_CNTR_SEAL_NO[] cn2 = new Booking_CNTR_SEAL_NO[10];
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====
            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();

            rp.xr_CUST_Name.Text = "";
            if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = pop_Cust_ID.Text + "/ " + txt_Cust_Name.Text.Trim();

            rp.xr_Ship_Method.Text = cbo_Ship_Method.Text.Trim();
            rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();
            rp.xr_Ship_Type.Text = cbo_Ship_Type.Text.Trim();
            rp.xr_CUST_Tel.Text = txt_Cust_TEL.Text.Trim();
            rp.xr_cust_fax.Text = txt_Cust_FAX.Text.Trim();
            rp.xr_cust_email.Text = txt_Cust_EMail.Text.Trim();
            rp.xr_fm_sales_name.Text = txt_FM_Sales_Name.Text.Trim();
            rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            rp.xr_fm_op_name.Text = txt_FM_OP_Name.Text.Trim();

            rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
            rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();
            
            // 2016 - 07 - 05 김도연 Final Destination 추가
            if (txt_Final_D_Name.Text.Trim() != "")
                rp.xr_Final_Name.Text = txt_Final_D_Name.Text.Trim();
            else
                rp.xr_Final_Name.Text = "";

            rp.xr_pkg_qty.Text = "";
            if (txt_PKG_QTY.Text.Trim() != "") rp.xr_pkg_qty.Text = txt_PKG_QTY.Text.Trim() + cbo_UNIT.Text.Trim();

            if (txt_G_WT.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_G_WT.Text.Trim() + " KGS";
                else
                    rp.xr_pkg_qty.Text = txt_G_WT.Text.Trim() + " KGS";
            }

            if (txt_Dimension.Text.Trim() != "")
            {
                if (rp.xr_pkg_qty.Text != "")
                    rp.xr_pkg_qty.Text = rp.xr_pkg_qty.Text + "/ " + txt_Dimension.Text.Trim() + " CBM";
                else
                    rp.xr_pkg_qty.Text = txt_Dimension.Text.Trim() + " CBM";
            }

            //if (txt_PKG_QTY.Text.Trim() != "")
            //{
            //    rp.xr_pkg_qty.Text = txt_PKG_QTY.Text.Trim() + " CTNS";
            //}
            //else
            //{
            //    rp.xr_pkg_qty.Text = "";
            //}

            //if (txt_G_WT.Text.Trim() != "")
            //{
            //    rp.xr_g_wt.Text = txt_G_WT.Text.Trim() + " KGS";
            //}
            //else
            //{
            //    rp.xr_g_wt.Text = "";
            //}

            //if (txt_Dimension.Text.Trim() != "")
            //{
            //    rp.xr_dimension.Text = txt_Dimension.Text.Trim() + " CBM";
            //}
            //else
            //{
            //    rp.xr_dimension.Text = "";
            //}

            rp.xr_booking_no.Text = txt_Booking_No.Text.Trim();

            if (rad_FCL.Checked == true) rp.xr_carrier_name.Text = txt_Carr_Name.Text.Trim();
            if (rad_LCL.Checked == true) rp.xr_carrier_name.Text = txt_CoLoad_Name.Text.Trim();

            rp.xr_fr_term.Text = cbo_Term.Text.Trim();
            rp.xr_item_name.Text = txt_Item_Name.Text.Trim();
            rp.xr_cntr_qty.Text = txt_CNTR_QTY.Text.Trim();

            rp.xr_cntr_seal_no.Text = "";
            if (txt_CNTR_Seal_No.Text.Trim() != "M-CNTR")
                rp.xr_cntr_seal_no.Text = txt_CNTR_Seal_No.Text.Trim();

            if (txt_Voyage.Text.Trim() == "")
                rp.xr_Vessel_Voyage.Text = "";
            else
                rp.xr_Vessel_Voyage.Text = txt_Vessel.Text.Trim() + "/ " + txt_Voyage.Text.Trim();

            //===== 2016-05-19 add
            if (txt_Agent_POL_Name.Text.Trim() == "")
                rp.xr_pol_agent_name.Text = "";
            else
                rp.xr_pol_agent_name.Text = pop_POL_Agent.Text + "/ " + txt_Agent_POL_Name.Text.Trim();

            if (txt_Agent_POD_Name.Text.Trim() == "")
                rp.xr_pod_agent_name.Text = "";
            else
                rp.xr_pod_agent_name.Text = pop_POD_Agent.Text + "/ " + txt_Agent_POD_Name.Text.Trim();

            if (txt_PO_No.Text.Trim() == "")
                rp.xr_p_o_number.Text = "";
            else
                rp.xr_p_o_number.Text = txt_PO_No.Text.Trim();

            rp.xr_mbl_no.Text = cbo_MBL_No.Text.Trim();
            if (cbo_HBL_No.Properties.Items.Count > 1)
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim() + " 외 " + (cbo_HBL_No.Properties.Items.Count-1).ToString() + "건";
            }
            else
            {
                rp.xr_hbl_no.Text = cbo_HBL_No.Text.Trim();
            }
            

            //rp.xr_port_1_d_name.Text = txt_Port_1_From_Name.Text.Trim();
            //rp.xr_port_1_a_name.Text = txt_Port_1_To_Name.Text.Trim();

            if (dtm_Port_1_ETD.Text.Trim() != "")
            {
                if (dtm_Port_1_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim();
            }

            if (dtm_Port_1_ETA.Text.Trim() != "")
            {
                if (dtm_Port_1_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim();
            }

            //rp.xr_port_2_d_name.Text = txt_Port_2_From_Name.Text.Trim();
            //rp.xr_port_2_a_name.Text = txt_Port_2_To_Name.Text.Trim();

            //if (dtm_Port_2_ETD.Text.Trim() != "")
            //{
            //    if (dtm_Port_2_ETD.Text.Trim().Substring(0, 1) == "_")
            //        rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            //    else
            //        rp.xr_port_2_etd.Text = dtm_Port_2_ETD.Text.Trim();
            //}

            //if (dtm_Port_2_ETA.Text.Trim() != "")
            //{
            //    if (dtm_Port_2_ETA.Text.Trim().Substring(0, 1) == "_")
            //        rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim().Replace("-", "").Replace("_", "");
            //    else
            //        rp.xr_port_2_eta.Text = dtm_Port_2_ETA.Text.Trim();
            //}

            //rp.xr_port_3_d_name.Text = txt_Port_3_From_Name.Text.Trim();
            //rp.xr_port_3_a_name.Text = txt_Port_3_To_Name.Text.Trim();

            //if (dtm_Port_3_ETD.Text.Trim() != "")
            //{
            //    if (dtm_Port_3_ETD.Text.Trim().Substring(0, 1) == "_")
            //        rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim().Replace("-", "").Replace("_", "");
            //    else
            //        rp.xr_port_3_etd.Text = dtm_Port_3_ETD.Text.Trim();
            //}

            //if (dtm_Port_3_ETA.Text.Trim() != "")
            //{
            //    if (dtm_Port_3_ETA.Text.Trim().Substring(0, 1) == "_")
            //        rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim().Replace("-", "").Replace("_", "");
            //    else
            //        rp.xr_port_3_eta.Text = dtm_Port_3_ETA.Text.Trim();
            //}

            rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim() + " " + txt_Cargo_Close_Time.Text.Trim();
            rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim() + " " + txt_Doc_Close_Time.Text.Trim();

            rp.xr_up_place.Text = "";
            if (txt_Up_Name.Text.Trim() != "") rp.xr_up_place.Text = txt_Up_Name.Text.Trim();

            rp.xr_down_place.Text = "";
            if (txt_Down_Name.Text.Trim() != "") rp.xr_down_place.Text = txt_Down_Name.Text.Trim();

            rp.xr_pickup_tm.Text = dtm_Pickup_TM.Text.Trim() + " " +txt_Pickup_Time.Text.Trim();
            rp.xr_pickup_tel.Text = txt_Place_TEL.Text.Trim();
            rp.xr_pickup_pic.Text = txt_Place_PIC.Text.Trim();
            rp.xr_pickup_place.Text = txt_Place_Addr.Text.Trim();

            //===== 2016-08-08 반입지 추가
            rp.xr_bring_pic.Text = txt_Bring_PIC.Text.Trim();
            rp.xr_bring_tel.Text = txt_Bring_TEL.Text.Trim();
            rp.xr_bring_place.Text = txt_Bring_Addr.Text.Trim();

            rp.xr_Truck_Name.Text = txt_Truck_Name.Text.Trim();
            rp.xr_Clearance.Text = txt_Clearance_Name.Text.Trim();
            rp.xr_Insurance.Text = txt_Insurance_Name.Text.Trim();

            rp.xr_Direct_BL.Text = "";
            if (chk_Direct_BL.Checked == true)
                rp.xr_Direct_BL.Text = "DIRECT B/L";

            // 2016 - 06 - 28 
            rp.xr_DG_Cargo.Text = "";

            rp.xr_FCL_LCL.Text = "";
            if (rad_FCL.Checked == true)
            {
                rp.xr_FCL_LCL.Text = "FCL Cargo";
                // 2016 - 06 - 28
                if (chk_DG_Cargo.Checked == true)
                    rp.xr_DG_Cargo.Text = "Dangerous Goods Cargo";
            }
            if (rad_LCL.Checked == true) rp.xr_FCL_LCL.Text = "LCL Cargo";

            //=====
            rp.xr_OFRT_B.Text = ""; rp.xr_OFRT_S.Text = ""; rp.xr_Trucking_B.Text = ""; rp.xr_Trucking_S.Text = "";
            rp.xr_Custom_B.Text = ""; rp.xr_Custom_S.Text = ""; rp.xr_Insu_B.Text = ""; rp.xr_Insu_S.Text = ""; rp.xr_Handling_B.Text = ""; rp.xr_Handling_S.Text = "";
            rp.xr_CFS.Text = ""; rp.xr_THC.Text = ""; rp.xr_WFAGE.Text = ""; rp.xr_Profit.Text = "";                                              

            //=====
            rp.xr_Remark_1.Text = mom_Remark.Text.Trim();

            //rp.xr_Remark_1.Text = txt_Remark_1.Text.Trim();
            //rp.xr_Remark_2.Text = txt_Remark_2.Text.Trim();
            //rp.xr_Remark_3.Text = txt_Remark_3.Text.Trim();
            //rp.xr_Remark_4.Text = txt_Remark_4.Text.Trim();
            //rp.xr_Remark_5.Text = txt_Remark_5.Text.Trim();

            //===== Container 추가 정보 표시
            rp.xr_CNTR_Seal_No_M.Text = "";
            sTemp = f_om_cntr_seal.get_CNTR_Seal(txt_B_REF_No.Text.Trim());
            if (sTemp != "")
            {
                if (sTemp.Length < 100) rp.xr_CNTR_Seal_No_M.Text = sTemp;
                else
                {
                    rp.xr_CNTR_Seal_No_M.Text = "라이더 처리";
                    rp.CreateDocument();
                    cn.xr_CNTR_Seal_No_M.Text = sTemp;
                    cn.CreateDocument();
                    rp.Pages.AddRange(cn.Pages);

                    //for (int i = 0; i < 10; i++)
                    //{
                    //    cn2[i] = new Booking_CNTR_SEAL_NO();
                    //    cn2[i].xr_CNTR_Seal_No_M.Text = i.ToString();
                    //    cn2[i].CreateDocument();

                    //    rp.Pages.AddRange(cn2[i].Pages);
                    //}
                    
                    rp.PrintingSystem.ContinuousPageNumbering = true;
                }
            }

            //=====
            if (sFlag == "PRINT")
            {
                rp.ShowPreview();
            }

            if (sFlag == "PDF")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToPdf(dlg.FileName + ".pdf");
                    Application.DoEvents();
                    XtraMessageBox.Show("PDF File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void cmd_Make_Excel_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
                make_Print_PDF("EXCEL");
            else
                make_AIR_Print_PDF("EXCEL");
        }

        private void pop_UP_Enter(object sender, EventArgs e)
        {
            //=====
            pop_UP.Properties.PopupControl = pop_Help1;
        }

        private void pop_UP_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_shed.get_Full_Shed();
            grd_Help1_View.Columns[0].FieldName = "shed_id";
            grd_Help1_View.Columns[1].FieldName = "shed_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHED UP CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Down_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Down.Properties.PopupControl = pop_Help1;
        }

        private void pop_Down_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_shed.get_Full_Shed_Consignee();
            grd_Help1_View.Columns[0].FieldName = "SHED_ID";
            grd_Help1_View.Columns[1].FieldName = "SHED_NAME";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHED DOWN CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Down_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void txt_Place_Seq_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (txt_Place_Seq.Text == "")
                {
                    txt_Place_TEL.Focus();
                    return;
                }

                //=====
                dt_1 = f_co_cust_3.get_Full_CUST3(pop_Cust_ID.Text.Trim(), txt_Place_Seq.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Place_TEL.Text = dt_1.Rows[0]["PIC_TEL"].ToString().Trim();
                    txt_Place_PIC.Text = dt_1.Rows[0]["PIC_NAME"].ToString().Trim();
                    txt_Place_Addr.Text = dt_1.Rows[0]["PICKUP_PLACE"].ToString().Trim();
                    txt_Place_TEL.Focus();
                }
                else
                {
                    XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //txt_Place_Seq.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void cmd_Copy_Click(object sender, EventArgs e)
        {
            //=====
            string sCheck_Copy = "";
            CheckEdit[] Array_Check_Edit = { chk_COPY_MBL_HBL,       chk_COPY_Customer,            chk_COPY_Close_Time,
                                             chk_COPY_Up_Place,      chk_COPY_Down_Place,          chk_COPY_Trucker, 
                                             chk_COPY_Clearance,     chk_COPY_Insurance,           chk_COPY_POL_POD,
                                             chk_COPY_Vessel_Voyage, chk_COPY_Carrier_Liner,       chk_COPY_Co_Load,
                                             chk_COPY_POL_POD_Agent, chk_COPY_PKG_QTY,             chk_COPY_Dimension,
                                             chk_COPY_Gross_WT,      chk_COPY_Charge_WT,           chk_COPY_ETD_ETA,
                                             chk_COPY_Container_QTY, chk_COPY_Container_Seal_No,   chk_COPY_Booking_No,
                                             chk_COPY_FM,            chk_COPY_FRT_Charge,          chk_COPY_JOB_Customs, 
                                             chk_COPY_JOB_Truck,     chk_COPY_JOB_Insurance,       chk_COPY_JOB_Document,  
                                             chk_COPY_JOB_Packing,   chk_COPY_JOB_CFS,             chk_COPY_JOB_Mail_0, 
                                             chk_COPY_JOB_Mail_1,    chk_COPY_JOB_Mail_2,          chk_COPY_JOB_Mail_3, 
                                             chk_COPY_JOB_Mail_4};

            //===== Customer ID가 KEY값이기 때문에 없으면 리턴
            if (pop_Cust_ID.Text == "")
                return;

            //=====
            txt_B_REF_No.Text = "";


            /*---------------------------------------------------------------------------------
              1. MBL / HBL No           2. Customer PIC             3. Close Time
              4. Up Place               5. Down Place               6. Trucker
              7. Clearance              8. Insurance                9. POL / POD
             10. Vessel / Voyage       11. Carrier / Liner         12. Co-Load
             13. POL / POD Agent       14. PKG QTY                 15. Dimension
             16. Gross W/T             17. Charge W/T              18. ETD / ETA
             19. Container QTY         20. Container / Seal No     21. Booking No
             22. FORMAN PIC            23. Freight Charge          24. Customs
             25. Truck                 26. Insurance               27. Document
             28. Packing               29. CFS                     30. Booking Mail
             31. Pre-Alert Mail        32. Arrival Notics Mail     33. Delivery Order Mail
             34. SSR Mail 
           -----------------------------------------------------------------------------------*/

            dr_1 = f_om_booking_copy_check.get_Booking_Copy_Check(pop_Cust_ID.Text.Trim());

            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCheck_Copy = dr_1["check_copy"].ToString().Trim();
            }

            dr_1.Close();

            for (int i = 0; i < sCheck_Copy.Length; i++)
            {
                if (sCheck_Copy.Substring(i, 1) == "Y") Array_Check_Edit[i].Checked = true;
            }

            pnl_Copy.Location = new Point(1267 / 2 - pnl_Copy.Size.Width / 2,
                                         757 / 2 - pnl_Copy.Size.Height / 2);
            pnl_Copy.Anchor = AnchorStyles.None;
            pnl_Copy.Visible = true;
        }

        private void cmd_Reason_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Reason.Visible = false;
        }

        private void cmd_Reason_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;
            string sHBL_No_Text = null;
            string sCIPL_DIR = "", s_New_CIPL_File_Name = "", sCustoms_DIR = "", s_New_Customs_No_File_Name = "";

            //=====
            if (txt_B_REF_No.Text == "")
            {
                XtraMessageBox.Show("Booking Referance-No exist...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (mom_Reason.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please enter Edit Reason...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            //===== 일단은 Delete
            //sResult = f_om_booking.delete_Booking(txt_B_REF_No.Text.Trim());
            //Application.DoEvents();

            //===== Delete HBL No Table
            sResult = f_om_booking.delete_HBL_No(txt_B_REF_No.Text.Trim());
            Application.DoEvents();

            //===== Save HBL No Table
            for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
            {
                sResult = f_om_booking.save_HBL_No(txt_B_REF_No.Text.Trim(), (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                if (i == 0)
                {
                    sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                }
                else
                {
                    sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                }
            }

            //===== 다시 저장 Save (Update)
            //sResult = f_om_booking.save_Booking(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
            sResult = f_om_booking.update_Booking_SI(this, txt_B_REF_No.Text.Trim(), sHBL_No_Text, txt_WriteBy.Text.Trim());
            Application.DoEvents();

            //===== Update Booking Code 2016-06-03 김도연
            //sResult = f_om_b_add_customer.update_booking_code(this, txt_B_REF_No.Text.Trim());

            if (pop_Cnee.Text.Trim() != "" || txt_Inv_Number.Text.Trim() != "" || txt_Work_1.Text.Trim() != "" || txt_Work_2.Text.Trim() != "" || txt_Work_3.Text.Trim() != "" || txt_C_Agent_1.Text.Trim() != "" || txt_C_Agent_2.Text.Trim() != "" || txt_C_Agent_3.Text.Trim() != "" || txt_C_Agent_4.Text.Trim() != "" || txt_C_Agent_5.Text.Trim() != "")
            {
                sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
                sResult = f_om_b_add_customer.save_Booking_SI(this, txt_B_REF_No.Text.Trim(), txt_WriteBy.Text.Trim(), "N", "UPDATE");
            }
            else
            {
                sResult = f_om_b_add_customer.delete_booking_code(txt_B_REF_No.Text.Trim());
            }


            Application.DoEvents();           

            //===== 업무팀에 Notics 통보
            sResult = f_om_notics.get_Notics("BOOKING", txt_B_REF_No.Text.Trim());

            if (sResult == "NOT")
            {
                if (pop_FM_OP.Text.Trim() != "")
                    sResult = f_om_notics.save_Notics("BOOKING", txt_B_REF_No.Text.Trim(), Common.comVarUserID, pop_FM_OP.Text.Trim(), "", "");
            }

            //===== 재 Save 즉 Data 변경 사유 저장
            if (mom_Reason.Text != "")
            {
                f_om_booking_modi_reason.save_Booking_Modi_Reason(txt_B_REF_No.Text.Trim(), mom_Reason.Text.Trim());
            }

            //=====
            cmd_Search_Click(null, null);

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

            XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            txt_B_REF_No.Focus();
        }

        private void cmd_REASON_Exist_Click(object sender, EventArgs e)
        {
            //=====
            string sW_DT = null;
            string sM_Reason = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            frmBooking_M_Reason _frm = new frmBooking_M_Reason();
            _frm.Size = new System.Drawing.Size(654, 318);

            dr_1 = f_om_booking_modi_reason.get_Booking_Modi_Reason(txt_B_REF_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sW_DT = dr_1["W_DT"].ToString().Trim();
                    sM_Reason = dr_1["M_REASON"].ToString().Trim();
                    sM_Reason = sM_Reason.Replace("\r\n", " ");

                    _frm.mom_Reason.Text += "[" + sW_DT.Substring(0, 4) + "-" + sW_DT.Substring(4, 2) + "-" + sW_DT.Substring(6, 2) + "]" +" " + sM_Reason + "\r\n";
                }
            }
            dr_1.Close();

            _frm.ShowDialog();

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cbo_Ship_Method_TextChanged(object sender, EventArgs e)
        {
            //=====

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                txt_Vessel.Enabled = true; txt_Vessel.BackColor = Color.White;
                txt_Voyage.Enabled = true; txt_Voyage.BackColor = Color.White;
                rad_FCL.Enabled = true; rad_FCL.Checked = true;
                rad_LCL.Enabled = true; rad_LCL.Checked = false;
                cbo_CargoType.Enabled = true; cbo_CargoType.Text = "CY/CY"; cbo_CargoType.BackColor = Color.White;
                txt_CNTR_QTY.Enabled = true; txt_CNTR_QTY.BackColor = Color.White;
                txt_CNTR_Seal_No.Enabled = true; txt_CNTR_Seal_No.BackColor = Color.White;
                txt_Booking_No.Enabled = true; txt_Booking_No.BackColor = Color.White;

                txt_Port_1_FLTNo.Text = ""; txt_Port_1_FLTNo.Enabled = false; txt_Port_1_FLTNo.BackColor = Color.FromArgb(224, 224, 224);
                txt_Port_2_FLTNo.Text = ""; txt_Port_2_FLTNo.Enabled = false; txt_Port_2_FLTNo.BackColor = Color.FromArgb(224, 224, 224);
                txt_Port_3_FLTNo.Text = ""; txt_Port_3_FLTNo.Enabled = false; txt_Port_3_FLTNo.BackColor = Color.FromArgb(224, 224, 224);

                txt_Port_1_ETD_Time.Text = ""; txt_Port_1_ETD_Time.Enabled = false; txt_Port_1_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
                txt_Port_1_ETA_Time.Text = ""; txt_Port_1_ETA_Time.Enabled = false; txt_Port_1_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

                txt_Port_2_ETD_Time.Text = ""; txt_Port_2_ETD_Time.Enabled = false; txt_Port_2_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
                txt_Port_2_ETA_Time.Text = ""; txt_Port_2_ETA_Time.Enabled = false; txt_Port_2_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

                txt_Port_3_ETD_Time.Text = ""; txt_Port_3_ETD_Time.Enabled = false; txt_Port_3_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
                txt_Port_3_ETA_Time.Text = ""; txt_Port_3_ETA_Time.Enabled = false; txt_Port_3_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

                cbo_CNTR.Enabled = true; cbo_CNTR.Text = ""; cbo_CNTR.BackColor = Color.White;
                cbo_CNT.Enabled = true; cbo_CNT.Text = ""; cbo_CNT.BackColor = Color.White;

                txt_C_WT.Enabled = false; txt_C_WT.BackColor = Color.FromArgb(224, 224, 224);
               
            }
            else
            {
               
                txt_Port_1_FLTNo.Enabled = true; txt_Port_1_FLTNo.BackColor = Color.White;
                txt_Port_2_FLTNo.Enabled = true; txt_Port_2_FLTNo.BackColor = Color.White;
                txt_Port_3_FLTNo.Enabled = true; txt_Port_3_FLTNo.BackColor = Color.White;

                txt_Port_1_ETD_Time.Enabled = true; txt_Port_1_ETD_Time.BackColor = Color.White;
                txt_Port_1_ETA_Time.Enabled = true; txt_Port_1_ETA_Time.BackColor = Color.White;
                
                txt_Port_2_ETD_Time.Enabled = true; txt_Port_2_ETD_Time.BackColor = Color.White;
                txt_Port_2_ETA_Time.Enabled = true; txt_Port_2_ETA_Time.BackColor = Color.White;

                txt_Port_3_ETD_Time.Enabled = true; txt_Port_3_ETD_Time.BackColor = Color.White;
                txt_Port_3_ETA_Time.Enabled = true; txt_Port_3_ETA_Time.BackColor = Color.White;

                txt_Vessel.Text = ""; txt_Vessel.Enabled = false; txt_Vessel.BackColor = Color.FromArgb(224, 224, 224);
                txt_Voyage.Text = ""; txt_Voyage.Enabled = false; txt_Voyage.BackColor = Color.FromArgb(224, 224, 224);
                rad_FCL.Enabled = false; rad_FCL.Checked = false;
                rad_LCL.Enabled = false; rad_LCL.Checked = false;
                cbo_CargoType.Enabled = false; cbo_CargoType.Text = ""; cbo_CargoType.BackColor = Color.FromArgb(224, 224, 224);
                txt_CNTR_QTY.Text = ""; txt_CNTR_QTY.Enabled = false; txt_CNTR_QTY.Text = ""; txt_CNTR_QTY.BackColor = Color.FromArgb(224, 224, 224);
                txt_CNTR_Seal_No.Text = ""; txt_CNTR_Seal_No.Enabled = false; txt_CNTR_Seal_No.Text = ""; txt_CNTR_Seal_No.BackColor = Color.FromArgb(224, 224, 224);
                txt_Booking_No.Text = ""; txt_Booking_No.Enabled = false; txt_Booking_No.Text = ""; txt_Booking_No.BackColor = Color.FromArgb(224, 224, 224);

                cbo_CNTR.Enabled = false; cbo_CNTR.Text = ""; cbo_CNTR.BackColor = Color.FromArgb(224, 224, 224);
                cbo_CNT.Enabled = false; cbo_CNT.Text = ""; cbo_CNT.BackColor = Color.FromArgb(224, 224, 224);

                txt_C_WT.Enabled = true; 
            }

        }

        public void cmd_Mail_Alert_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_1");
        }

        private void mail_send_main(string sArg_Mail_Type)
        {
            //=====
            string sREF_No = null;
            string sCust_Name = null;
            string sCust_ID = null;
            string sMail_Addr = null;
            string sMail_Receiver = null;
            string sMail_CC = null;
            string sSalesID = null;
            string sMBL_No = null, sDir_BL = null;
            string sHBL_No = null;
            string sVessel = null;
            string sVoyage = null;
            string sFLT_No = null;
            string sPOL = null;
            string sPOD = null;
            string sPORT_1_ETD = null;
            string sPORT_1_ETD_Time = null;
            string sPORT_1_ETA = null;
            string sPORT_1_ETA_Time = null;
            string sPKG_QTY = null;
            string sG_WT = null;
            string sDIMENSION = null;
            string sCargo_Detail = null;
            string sContents = null;
            string sCntr_Qty = null;

            //=====
            sREF_No = txt_B_REF_No.Text.ToString().Trim();

            dt_1 = f_om_booking.get_Booking(sREF_No);
            if (dt_1.Rows.Count > 0)
            {
                sCust_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                sMBL_No = dt_1.Rows[0]["MBL_NO"].ToString().Trim();
                sDir_BL = dt_1.Rows[0]["DIRECT_BL"].ToString().Trim();
                sHBL_No = dt_1.Rows[0]["HBL_NO"].ToString().Trim();
                sPOL = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                sVessel = dt_1.Rows[0]["VESSEL"].ToString().Trim();
                sVoyage = dt_1.Rows[0]["VOYAGE"].ToString().Trim();
                sFLT_No = dt_1.Rows[0]["FLT_NO_1"].ToString().Trim();
                sPOD = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                sPORT_1_ETD = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();
                sPORT_1_ETD_Time = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim();
                sPORT_1_ETA = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                sPORT_1_ETA_Time = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim();

                sPKG_QTY = dt_1.Rows[0]["PKG_QTY"].ToString();
                if (sPKG_QTY != "") sPKG_QTY = string.Format("{0:#,###.##}", double.Parse(sPKG_QTY));

                sG_WT = dt_1.Rows[0]["G_WT"].ToString();
                if (sG_WT != "") sG_WT = string.Format("{0:#,###.##}", double.Parse(sG_WT));

                sDIMENSION = dt_1.Rows[0]["DIMENSION"].ToString();
                if (sDIMENSION != "") sDIMENSION = string.Format("{0:#,###.##}", double.Parse(sDIMENSION));


                //======
                sCntr_Qty = dt_1.Rows[0]["CNTR_QTY"].ToString().Trim();
                sCargo_Detail = sPKG_QTY + "CNT" + "/ " + sG_WT + "KG" + "/ " + sDIMENSION + "CBM";

                if (sArg_Mail_Type == "Mail_1")
                {
                    if (cbo_Ship_Method.Text == "OCEAN") sContents = "상기 선적 건이 " + Common.convert_8_DateTime(sPORT_1_ETD) + " 에 On Board 및 출항 하였음을 통보 드립니다.";
                    if (cbo_Ship_Method.Text == "AIR") sContents = "상기 선적 건이 " + Common.convert_8_DateTime(sPORT_1_ETD) + " " + Common.convert_4_Time(sPORT_1_ETD_Time) + " 에 On Board 및 출항 하였음을 통보 드립니다.";
                }

                if (sArg_Mail_Type == "Mail_2")
                {
                    if (cbo_Ship_Method.Text == "OCEAN") sContents = "FOR THIS SHIPMENT, PLEASE BE INFORMED VESSEL ARRIVAL DATE " +
                                                                     "해당 선적건의 실제 도착일을 통지해드리니 위 정보를 참고 부탁 드립니다.";
                    if (cbo_Ship_Method.Text == "AIR") sContents = "해당 선적건의 실제 도착일을 통지해드리니 위 정보를 참고 부탁 드립니다.";
                }

                if (sArg_Mail_Type == "Mail_3")
                {
                    sCargo_Detail += "/ " + sCntr_Qty;
                    sContents = "상기 선적건 D/O Release 되었음을 통보 드립니다.";
                }
            }
            dt_1.Dispose();

            //=====
            if (sCust_ID != "" && sCust_ID != null)
            {
                //===== 
                
                frmMail_Send_SI _frm = new frmMail_Send_SI(this);

                _frm.lst_Receiver.Items.Clear();
                _frm.lst_CC.Items.Clear();

                //=====
                _frm.lbl_Mail_Type.Text = sArg_Mail_Type;

                //===== 고객 전달 Mail 
                dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
                    sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
                    if (sMail_Addr != "")
                        _frm.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
                }
                dt_1.Dispose();

                //===== FORMAN 영업사운 mail
                dt_1 = f_co_customer.get_Customer(sCust_ID);
                if (dt_1.Rows.Count > 0)
                {
                    sCust_Name = dt_1.Rows[0]["CUST_ENAME"].ToString().Trim();
                    sSalesID = dt_1.Rows[0]["SALESMAN"].ToString().Trim();
                }
                dt_1.Dispose();

                _frm.lbl_B_REF_No.Text = txt_J_B_REF_No.Text.Trim();
                _frm.lbl_CUST_ID.Text = sCust_ID;
                _frm.lbl_CUST_Name.Text = sCust_Name;

                dt_1 = f_co_user.Get_USER(sSalesID);
                if (dt_1.Rows.Count > 0)
                    sMail_CC = dt_1.Rows[0]["EMAIL"].ToString().Trim();

                dt_1.Dispose();

                if (Common.comVarUserEMail != "")
                    _frm.lst_CC.Items.Add("[" + Common.comVarUser_K_Name + "] " + Common.comVarUserEMail);

                if (sMail_CC != "" && sMail_CC != null)
                    _frm.lst_CC.Items.Add("[" + sSalesID + "] " + sMail_CC);

                // DIRECT B/L Check
                if (sDir_BL == "Y")
                {
                    _frm.lbl_MH_BL_NO.Text = "MASTER B/L NO";
                    _frm.txt_HBL_No.Text = sMBL_No;
                }
                else
                {
                    _frm.lbl_MH_BL_NO.Text = "HOUSE B/L NO";
                    _frm.txt_HBL_No.Text = sHBL_No;
                }

                if (sArg_Mail_Type == "Mail_1")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] On Board Shipment Advice";
                    _frm.txt_Mail_Guide.Text = "[ DEPARTURE NOTICE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** On Board Shipment Advice ***";
                    _frm.lbl_ATD_ATA.Text = "ATD";
                }

                if (sArg_Mail_Type == "Mail_2")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] Shipment Arrival Advice";
                    _frm.txt_Mail_Guide.Text = "[ ARRIVAL NOTICE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** Shipment Arrival Advice ***";
                    _frm.lbl_ATD_ATA.Text = "ATA";
                }

                if (sArg_Mail_Type == "Mail_3")
                {
                    //===== Subject
                    _frm.txt_Subject.Text = "[ FORMAN SHIPPING ] D/O Release";
                    _frm.txt_Mail_Guide.Text = "[ DELEVERY ORDER RELEASE ]";
                    _frm.txt_Mail_Guide_1.Text = "*** Shipment D/O Release ***";
                    _frm.lbl_ATD_ATA.Text = "ATA";
                }

                if (cbo_Ship_Method.Text == "OCEAN")
                {
                    _frm.lbl_Vessel_FLT.Text = "Vessel Name";
                    _frm.txt_VESSEL_FLTNo.Text = sVessel + " " + sVoyage;
                    _frm.lbl_Ship_Type.Text = "OCEAN";

                    if (sArg_Mail_Type == "Mail_1") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETD);
                    if (sArg_Mail_Type == "Mail_2") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETA);
                }

                if (cbo_Ship_Method.Text == "AIR")
                {
                    _frm.lbl_Vessel_FLT.Text = "FLIGHT No";
                    _frm.txt_VESSEL_FLTNo.Text = sFLT_No;
                    _frm.lbl_Ship_Type.Text = "AIR";

                    if (sArg_Mail_Type == "Mail_1") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETD) + " " + Common.convert_4_Time(sPORT_1_ETD_Time);
                    if (sArg_Mail_Type == "Mail_2") _frm.txt_ATD_ATA.Text = Common.convert_8_DateTime(sPORT_1_ETA) + " " + Common.convert_4_Time(sPORT_1_ETA_Time);
                }

                _frm.txt_POL.Text = sPOL;
                _frm.txt_POD.Text = sPOD;
                _frm.txt_Cargo_Detail.Text = sCargo_Detail;

                _frm.mom_Contents.Text = sContents;
                //_frm.txt_Contents.Text = sContents;

                //=====
                _frm.Size = new System.Drawing.Size(677, 653);
                _frm.ShowDialog();

            }
        }

        private void chk_Customs_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Customs.Checked == true)
                pnl_Customs.Visible = true;
            else
                pnl_Customs.Visible = false;

            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Truck_Arrangement_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Truck_Arrangement.Checked == true)
                pnl_Truck_Arrangement.Visible = true;
            else
                pnl_Truck_Arrangement.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_1_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_1.Checked == true)
                pnl_Mail_1.Visible = true;
            else
                pnl_Mail_1.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_2_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_2.Checked == true)
                pnl_Mail_2.Visible = true;
            else
                pnl_Mail_2.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_3_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_3.Checked == true)
                pnl_Mail_3.Visible = true;
            else
                pnl_Mail_3.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Mail_4_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_4.Checked == true)
                pnl_Mail_4.Visible = true;
            else
                pnl_Mail_4.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Customs_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Customs.Text == "Action")
            {
                cmd_Customs.Text = "Done";
                cmd_Customs.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Customs.Text = "Action";
                cmd_Customs.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Truck_Arrangement_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Truck_Arrangement.Text == "Action")
            {
                cmd_Truck_Arrangement.Text = "Done";
                cmd_Truck_Arrangement.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Truck_Arrangement.Text = "Action";
                cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void tab_Process_Leave(object sender, EventArgs e)
        {
            //=====
            if (cmd_DB_Sync.Visible == true)
                cmd_DB_Sync_Click(null, null);
        }

        private void tab_Booking_SelectedPageChanged(object sender, DevExpress.XtraTab.TabPageChangedEventArgs e)
        {
            //=====
            switch (tab_Booking.SelectedTabPage.Text.Trim())
            {
                case "Job Process Check":
                    //=====
                    cmd_DB_Sync.Visible = false;

                    if (rad_Lock.Checked == true)
                    {
                        chk_Customs.Enabled = false; txt_Customs.Enabled = false; cmd_Customs.Enabled = false;
                        chk_Truck_Arrangement.Enabled = false; txt_Truck_Arrangement.Enabled = false; cmd_Truck_Arrangement.Enabled = false;
                        chk_Insu.Enabled = false; txt_Insu.Enabled = false; cmd_Insu.Enabled = false;
                        chk_Doc.Enabled = false; cmd_Doc.Enabled = false;
                        chk_Packing.Enabled = false; txt_Packing.Enabled = false; cmd_Packing.Enabled = false;
                        chk_CFS.Enabled = false; txt_CFS.Enabled = false; cmd_CFS.Enabled = false;
                        chk_Mail_0.Enabled = false; cmd_Mail_0.Enabled = false;
                        chk_Mail_1.Enabled = false;  cmd_Mail_1.Enabled = false;
                        chk_Mail_2.Enabled = false;  cmd_Mail_2.Enabled = false;
                        chk_Mail_3.Enabled = false;  cmd_Mail_3.Enabled = false;
                        chk_Mail_4.Enabled = false;  cmd_Mail_4.Enabled = false;
                    }
                    else
                    {
                        chk_Customs.Enabled = true; txt_Customs.Enabled = true; cmd_Customs.Enabled = true;
                        chk_Truck_Arrangement.Enabled = true; txt_Truck_Arrangement.Enabled = true; cmd_Truck_Arrangement.Enabled = true;
                        chk_Insu.Enabled = true; txt_Insu.Enabled = true; cmd_Insu.Enabled = true;
                        chk_Doc.Enabled = true; cmd_Doc.Enabled = true;
                        chk_Packing.Enabled = true; txt_Packing.Enabled = true; cmd_Packing.Enabled = true;
                        chk_CFS.Enabled = true; txt_CFS.Enabled = true; cmd_CFS.Enabled = true;
                        chk_Mail_0.Enabled = true; cmd_Mail_0.Enabled = true;
                        chk_Mail_1.Enabled = true;  cmd_Mail_1.Enabled = true;
                        chk_Mail_2.Enabled = true;  cmd_Mail_2.Enabled = true;
                        chk_Mail_3.Enabled = true;  cmd_Mail_3.Enabled = true;
                        chk_Mail_4.Enabled = true;  cmd_Mail_4.Enabled = true;
                    }

                    break;

                default:
                    break;
            }
        }

        private void txt_Customs_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Truck_Arrangement_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_DB_Sync_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            if (cmd_DB_Sync.Enabled == false)
                return;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                Cursor.Current = Cursors.Default;
                return;
            }
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    Cursor.Current = Cursors.Default;
                    return;
                }
            }

            //=====
            if (txt_J_B_REF_No.Text.Trim() != "" && txt_J_CUST_ID.Text.Trim() != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Do you want to start database syncing...?   ", "[ Synchronization ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    Cursor.Current = Cursors.Default;
                    return;
                }

                //=====
                save_Job_Process_Check(txt_J_B_REF_No.Text.Trim(), txt_J_CUST_ID.Text.Trim());
                display_Job_Process_Check(txt_J_B_REF_No.Text.Trim(), txt_J_CUST_ID.Text.Trim());
            }

            //=====
            cmd_DB_Sync.Visible = false;

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void txt_B_REF_No_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text.Trim() == "") txt_J_B_REF_No.Text = "";
        }

        private void cmd_Caution_Click(object sender, EventArgs e)
        {
            //=====
            dr_1 = f_co_sop.get_SOP(pop_Cust_ID.Text.Trim());

            if (dr_1.HasRows)
            {
                frmCustomer _frm = new frmCustomer();
                _frm.txt_Customer_ID.Text = pop_Cust_ID.Text.Trim();
                _frm.cmdSearch_Click(null, null);
                _frm.Size = new System.Drawing.Size(1280, 850);
                _frm.StartPosition = FormStartPosition.CenterScreen;
                _frm.Show();
                _frm.tabMain.SelectedTabPage = _frm.page_SOP_Basic;
            }
            else
            {
                cmd_Caution.Visible = false;
            }

            dr_1.Close();


            ////=====
            //string sCaution_Text;

            ////=====
            //Cursor.Current = Cursors.WaitCursor;

            //sCaution_Text = "";

            //dr_1 = f_co_cust_5.get_Full_Cust5(pop_Cust_ID.Text.Trim());
            //if (dr_1.HasRows)
            //{
            //    dr_1.Read();
            //    sCaution_Text = dr_1["CAUTION_TEXT"].ToString();
            //}
            //dr_1.Close();

            ////=====
            //frmBookingCaution _frm = new frmBookingCaution();
            //_frm.Size = new System.Drawing.Size(1064, 478);

            //_frm.txt_B_REF_No.Text = txt_B_REF_No.Text.Trim();
            //_frm.txt_CUST_ID.Text = pop_Cust_ID.Text.Trim();
            //_frm.txt_CUST_Name.Text = txt_Cust_Name.Text.Trim();
            //_frm.mom_Attention.Text = sCaution_Text;

            //_frm.Show();

            ////=====
            //Cursor.Current = Cursors.Default;
        }

        private void txt_CWT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Charge_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_PKG_QTY_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Dimension_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_G_WT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }       

        private void chk_Insu_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Insu.Checked == true)
                pnl_Insu.Visible = true;
            else
                pnl_Insu.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void checkEdit4_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Doc.Checked == true)
                pnl_Doc.Visible = true;
            else
                pnl_Doc.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_Packing_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Packing.Checked == true)
                pnl_Packing.Visible = true;
            else
                pnl_Packing.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void chk_CFS_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_CFS.Checked == true)
                pnl_CFS.Visible = true;
            else
                pnl_CFS.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Insu_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_Packing_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void txt_CFS_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Insu_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Insu.Text == "Action")
            {
                cmd_Insu.Text = "Done";
                cmd_Insu.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Insu.Text = "Action";
                cmd_Insu.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Doc_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Doc.Text == "Action")
            {
                cmd_Doc.Text = "Done";
                cmd_Doc.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Doc.Text = "Action";
                cmd_Doc.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Packing_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_Packing.Text == "Action")
            {
                cmd_Packing.Text = "Done";
                cmd_Packing.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_Packing.Text = "Action";
                cmd_Packing.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_CFS_Click(object sender, EventArgs e)
        {
            //=====
            if (cmd_CFS.Text == "Action")
            {
                cmd_CFS.Text = "Done";
                cmd_CFS.Image = OMS.Properties.Resources.blue_ball;
            }
            else
            {
                cmd_CFS.Text = "Action";
                cmd_CFS.Image = OMS.Properties.Resources.red_ball;
            }
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void cmd_Mail_2_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_2");
        }

        private void cmd_Mail_3_Click(object sender, EventArgs e)
        {
            //=====
            mail_send_main("Mail_3");
        }

        private void cmd_Mail_4_Click(object sender, EventArgs e)
        {
            //=====
            //mail_send_main("Mail_4");

            

            //===== 임시로
            string sMail_DB_Result = "";

            XtraMessageBox.Show("SSR 관련 Mail 전송은 개발 중 입니다.  단지 SSR Mail 전송의 완료 기록은 저장이 됩니다...!   ", "[ Action / Done ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);

            if (txt_J_B_REF_No.Text.Trim() != "" && txt_J_CUST_ID.Text.Trim() != "")
            {
                sMail_DB_Result = f_om_job_check.update_Job_Check(txt_J_B_REF_No.Text, txt_J_CUST_ID.Text, "Mail_4");
                display_Job_Process_Check(txt_J_B_REF_No.Text, txt_J_CUST_ID.Text);
                cmd_DB_Sync.Visible = false;
            }
        }

        private void cmd_Add_CNTR_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Add_CNTR.Visible = false;
        }

        private void cmd_Add_CNTR_Click(object sender, EventArgs e)
        {
            //=====
            string sCNTR_Seal_No;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            pnl_Add_CNTR.Location = new Point(650, 200);
            pnl_Add_CNTR.Visible = true;

            mom_Add_CNTR.Text = "";

            sCNTR_Seal_No = f_om_cntr_seal.get_CNTR_Seal(txt_B_REF_No.Text.Trim());
            if (sCNTR_Seal_No != "")
            {
                mom_Add_CNTR.Text = sCNTR_Seal_No;
            }
            
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Add_CNTR_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (rad_Lock.Checked == true)
            {
                Cursor.Current = Cursors.Default;
                XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            else
            {
                sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
                if (sResult == "Y")
                {
                    Cursor.Current = Cursors.Default;
                    XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }

            if (txt_B_REF_No.Text.Trim() == "")
            {
                Cursor.Current = Cursors.Default;
                XtraMessageBox.Show("Booking No. not Found    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (Common.comVarUserID != txt_WriteBy.Text.Trim())
            {
                Cursor.Current = Cursors.Default;
                XtraMessageBox.Show("The entered(Write By) is incorrect.    not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //===== 일단은 지우고
            sResult = f_om_cntr_seal.delete_CNTR_Seal(txt_B_REF_No.Text.Trim());

            //===== Container 변경에 따른 사유 자동 입력
            f_om_booking_modi_reason.save_Booking_Modi_Reason(txt_B_REF_No.Text.Trim(), "CONTAINSER/SEAL_NO 변경");

            if (mom_Add_CNTR.Text.Trim() != "")
            {
                //=====
                sResult = f_om_cntr_seal.save_CNTR_Seal(txt_B_REF_No.Text.Trim(), mom_Add_CNTR.Text.Trim());
                sResult = f_om_booking.update_CNTR_Seal_No(txt_B_REF_No.Text.Trim(), "M-CNTR");
            }
            else
            {
                sResult = f_om_booking.update_CNTR_Seal_No(txt_B_REF_No.Text.Trim(), "");
            }
             
            //=====
            //cmd_Search_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

            XtraMessageBox.Show("Up-Date Completed...!   ", "[ Up-Date ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            txt_CNTR_Seal_No.Focus();
        }

        private void cbo_CNT_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            if (cbo_CNTR.Text != "" && cbo_CNT.Text != "")
            {
                if (txt_CNTR_QTY.Text == "")
                    txt_CNTR_QTY.Text = cbo_CNTR.Text + "*" + cbo_CNT.Text;
                else
                    txt_CNTR_QTY.Text = txt_CNTR_QTY.Text.Trim() + ", " + cbo_CNTR.Text + "*" + cbo_CNT.Text;
            }
        }

        private void cbo_CNT_Leave(object sender, EventArgs e)
        {
            //=====
            cbo_CNTR.Text = ""; cbo_CNT.Text = "";
        }

        private void pop_Truck_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck.Properties.PopupControl = pop_Help2;
        }

        private void pop_Truck_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "TRUCK");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ TRUCKER CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Clearance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Clearance.Properties.PopupControl = pop_Help2;
        }

        private void pop_Clearance_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void pop_Clearance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CLEARANCE");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ CLEARANCE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Insurance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Insurance.Properties.PopupControl = pop_Help2;
        }

        private void pop_Insurance_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void pop_Insurance_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "INSURANCE");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ INSURANCE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void cmd_Get_Customs_Click(object sender, EventArgs e)
        {
            //=====
            txt_Customs.Text = txt_Clearance_Name.Text.Trim();
        }

        private void cmd_Get_Truck_Arrangement_Click(object sender, EventArgs e)
        {
            //=====
            txt_Truck_Arrangement.Text = txt_Truck_Name.Text.Trim();
        }

        private void cmd_Get_Insu_Click(object sender, EventArgs e)
        {
            //=====
            txt_Insu.Text = txt_Insurance_Name.Text.Trim();
        }

        private void cmd_M_Item_Click(object sender, EventArgs e)
        {
            //=====
            if(txt_Item_Name.Text != "")
            {
                txt_Item_Name.Text = txt_Item_Name.Text.Trim() + ", Muti-Item";
            }
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            

        }

        private void pop_UP_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_UP.Text == "")
            {
                txt_Up_Name.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_1 = f_co_shed.get_Full_Shed(pop_UP.Text);
            if (dt_1.Rows.Count > 0)
            {
                txt_Up_Name.Text = dt_1.Rows[0]["SHED_CODE"].ToString().Trim() + "/ " + dt_1.Rows[0]["SHED_NAME"].ToString();
                txt_Place_TEL.Text = dt_1.Rows[0]["SHED_TEL"].ToString().Trim();
                txt_Place_PIC.Text = dt_1.Rows[0]["SHED_PIC"].ToString().Trim();
                txt_Place_Addr.Text = dt_1.Rows[0]["SHED_ADDR"].ToString().Trim();

                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("Shed Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_UP.Text = "";
                txt_Up_Name.Text = "";
                //pop_UP.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Down_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Down.Text == "")
            {
                txt_Down_Name.Text = "";
                //txt_Place_Seq.Focus();
                return;
            }

            //=====
            dt_1 = f_co_shed.get_Full_Shed_Consignee(pop_Down.Text);
            if (dt_1.Rows.Count > 0)
            {
                if (dt_1.Rows[0]["SHED_CODE"].ToString().Trim() != "CONSIGNEE")
                    txt_Down_Name.Text = dt_1.Rows[0]["SHED_CODE"].ToString().Trim() + "/ " + dt_1.Rows[0]["SHED_NAME"].ToString();
                else
                    txt_Down_Name.Text = dt_1.Rows[0]["SHED_NAME"].ToString();
                txt_Bring_TEL.Text = dt_1.Rows[0]["SHED_TEL"].ToString().Trim();
                txt_Bring_PIC.Text = dt_1.Rows[0]["SHED_PIC"].ToString().Trim();
                txt_Bring_Addr.Text = dt_1.Rows[0]["SHED_ADDR"].ToString().Trim();
                //txt_Place_Seq.Focus();
            }
            else
            {
                XtraMessageBox.Show("Shed Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Down.Text = "";
                txt_Down_Name.Text = "";
                txt_Bring_TEL.Text = "";
                txt_Bring_PIC.Text = "";
                txt_Bring_Addr.Text = "";
                //pop_Down.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Truck_Leave(object sender, EventArgs e)
        {
            //==== Truck PIC 초기화
            pop_Truck_PIC_ID.Text = "";
            txt_Truck_PIC_Name.Text = "";
            txt_Truck_PIC_Email.Text = "";

            //=====
            if (pop_Truck.Text == "")
            {
                txt_Truck_Name.Text = "";
                //pop_Clearance.Focus();
                return;
            }

            // 2016-06-10 자가 차량일경우 ReadOnly = false
            if (pop_Truck.Text.Trim() == "SELTRU")
            {
                txt_Truck_Name.Properties.ReadOnly = false;
                txt_Truck_Name.Focus();
            }
            else txt_Truck_Name.Properties.ReadOnly = true;

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Truck.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Truck_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Trucker Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck.Text = "";
                txt_Truck_Name.Text = "";
                //pop_Truck.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_Clearance_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Clearance.Text == "")
            {
                txt_Clearance_Name.Text = "";
                //pop_Insurance.Focus();
                return;
            }

            // 2016-06-10 자가 통관일경우 ReadOnly = false
            if (pop_Clearance.Text == "SELCUS")
            {
                txt_Clearance_Name.Properties.ReadOnly = false;
                txt_Clearance_Name.Focus();
            }
            else txt_Clearance_Name.Properties.ReadOnly = true;

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Clearance.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Clearance_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                //pop_Insurance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Clearance Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Clearance.Text = "";
                txt_Clearance_Name.Text = "";
                //pop_Clearance.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_Insurance_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Insurance.Text == "")
            {
                txt_Insurance_Name.Text = "";
                //pop_POL.Focus();
                return;
            }

            //2016-06-10 자가 보험일경우 ReadOnly = false
            if (pop_Insurance.Text == "SELINSU")
            {
                txt_Insurance_Name.Properties.ReadOnly = false;
                txt_Insurance_Name.Focus();
            }
            else txt_Insurance_Name.Properties.ReadOnly = true;


            //=====
            dt_1 = f_co_customer.get_Customer(pop_Insurance.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Insurance_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                //pop_POL.Focus();
            }
            else
            {
                XtraMessageBox.Show("Insurance Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Insurance.Text = "";
                txt_Insurance_Name.Text = "";
                //pop_Insurance.Focus();
            }


            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "")
            {
                txt_POL_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    pop_Port_1_From.Text = pop_POL.Text;
                    txt_Port_1_From_Name.Text = txt_POL_Name.Text;

                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POL.Text = "";
                    txt_POL_Name.Text = "";
                    //pop_POD.Focus();
                }
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_POL.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    pop_Port_1_From.Text = pop_POL.Text;
                    txt_Port_1_From_Name.Text = txt_POL_Name.Text;
                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POL.Text = "";
                    txt_POL_Name.Text = "";
                    //pop_POL.Focus();
                }
            }
            dt_1.Dispose();
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "")
            {
                txt_POD_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    pop_Port_1_To.Text = pop_POD.Text;
                    txt_Port_1_To_Name.Text = txt_POD_Name.Text;

                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POD.Text = "";
                    txt_POD_Name.Text = "";
                    //pop_POD.Focus();
                }
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_POD.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    pop_Port_1_To.Text = pop_POD.Text;
                    txt_Port_1_To_Name.Text = txt_POD_Name.Text;
                    //pop_Carr.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POD.Text = "";
                    txt_POD_Name.Text = "";
                    //pop_POD.Focus();
                }
            }
            dt_1.Dispose();
        }

        private void pop_Carr_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Carr.Text == "")
            {
                txt_Carr_Name.Text = "";
                //pop_Agent.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Carr.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Carr_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Agent.Focus();
            }
            else
            {
                XtraMessageBox.Show("Carrier / Liner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Carr.Text = "";
                txt_Carr_Name.Text = "";
                //pop_Carr.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_Agent_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD_Agent.Text == "")
            {
                txt_Agent_POD_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_POD_Agent.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Agent_POD_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("Carrier / Co-Load Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POD_Agent.Text = "";
                txt_Agent_POD_Name.Text = "";
                //pop_Agent.Focus();
            }


            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_Item_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Item.Text == "")
            {
                txt_Item_Name.Text = "";
                //cbo_Ship_Type.Focus();
                return;
            }

            //=====
            dt_1 = f_co_item.get_Item(pop_Item.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Item_Name.Text = dt_1.Rows[0]["ITEM_NAME"].ToString();
                //cbo_Ship_Type.Focus();
            }
            else
            {
                XtraMessageBox.Show("Item Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Item.Text = "";
                txt_Item_Name.Text = "";
                //pop_Item.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Port_1_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_From.Text == "")
            {
                txt_Port_1_From_Name.Text = "";
                //pop_Port_1_To.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_1_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_1_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_1_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_1_From.Text = "";
                    txt_Port_1_From_Name.Text = "";
                    //pop_Port_1_From.Focus();
                }
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_1_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_1_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_1_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_1_From.Text = "";
                    txt_Port_1_From_Name.Text = "";
                    //pop_Port_1_From.Focus();
                }
            }
            dt_1.Dispose();
        }

        private void pop_Port_1_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_1_To.Text == "")
            {
                txt_Port_1_To_Name.Text = "";
                //dtm_Port_1_ETD.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_1_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_1_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //dtm_Port_1_ETD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_1_To.Text = "";
                    txt_Port_1_To_Name.Text = "";
                    //pop_Port_1_To.Focus();
                }
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_1_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_1_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //txt_Port_1_FLTNo.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_1_To.Text = "";
                    txt_Port_1_To_Name.Text = "";
                    //pop_Port_1_To.Focus();
                }
            }
            dt_1.Dispose();
        }

        private void pop_Port_2_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_From.Text == "")
            {
                txt_Port_2_From_Name.Text = "";
                //pop_Port_2_To.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_2_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_2_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_2_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_2_From.Text = "";
                    txt_Port_2_From_Name.Text = "";
                    //pop_Port_2_From.Focus();
                }
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_2_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_2_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_2_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_2_From.Text = "";
                    txt_Port_2_From_Name.Text = "";
                    //pop_Port_2_From.Focus();
                }
            }

            dt_1.Dispose();
        }

        private void pop_Port_2_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_2_To.Text == "")
            {
                txt_Port_2_To_Name.Text = "";
                //dtm_Port_2_ETD.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_2_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_2_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //dtm_Port_2_ETD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_2_To.Text = "";
                    txt_Port_2_To_Name.Text = "";
                    //pop_Port_2_To.Focus();
                }

                dt_1.Dispose();

            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_2_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_2_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //txt_Port_2_FLTNo.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_2_To.Text = "";
                    txt_Port_2_To_Name.Text = "";
                    //pop_Port_2_To.Focus();
                }

                dt_1.Dispose();
            }
        }

        private void pop_Port_3_From_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_From.Text == "")
            {
                txt_Port_3_From_Name.Text = "";
                //pop_Port_3_To.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_3_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_3_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_3_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_3_From.Text = "";
                    txt_Port_3_From_Name.Text = "";
                    //pop_Port_3_From.Focus();
                }

                dt_1.Dispose();

            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_3_From.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_3_From_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_Port_3_To.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_3_From.Text = "";
                    txt_Port_3_From_Name.Text = "";
                    //pop_Port_3_From.Focus();
                }

                dt_1.Dispose();
            }
        }

        private void pop_Port_3_To_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Port_3_To.Text == "")
            {
                txt_Port_3_To_Name.Text = "";
                //dtm_Port_3_ETD.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Port_3_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_3_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //dtm_Port_3_ETD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_3_To.Text = "";
                    txt_Port_3_To_Name.Text = "";
                    //pop_Port_3_To.Focus();
                }

                dt_1.Dispose();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Port_3_To.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Port_3_To_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //txt_Port_1_FLTNo.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Port_3_To.Text = "";
                    txt_Port_3_To_Name.Text = "";
                    //pop_Port_3_To.Focus();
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
                //pop_FM_OP.Focus();
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                //pop_FM_OP.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
                //pop_FM_Sales.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_FM_OP_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_OP.Text.Trim() == "")
            {
                txt_FM_OP_Name.Text = "";
                //pop_FM_CS.Focus();
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_OP.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_OP_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                //pop_FM_CS.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_OP.Text = "";
                txt_FM_OP_Name.Text = "";
                //pop_FM_OP.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_FM_CS_Layout(object sender, LayoutEventArgs e)
        {
                
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                //pop_FR_Code.Focus();
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
                //pop_FR_Code.Focus();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_CS.Text = "";
                txt_FM_CS_Name.Text = "";
                //pop_FM_CS.Focus();
            }
            dt_1.Dispose();
        }       

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }
      
        private void cmd_OP_Save_Click(object sender, EventArgs e)
        {
            ////=====
            //string sResult;

            ////=====
            //if (txt_B_REF_No.Text == "") return;

            ////===== 권한 Check
            //if (Common.comVarOMS_Close_ACL != "Y")
            //{
            //    if (pop_FM_OP.Text != Common.comVarUserID)
            //    {
            //        XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        return;
            //    }
            //}

            ////===== 마감 Check
            //if (rad_Lock.Checked == true)
            //{
            //    XtraMessageBox.Show("Booking Data Closed.    not Delete...!   ", "[ Display Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    return;
            //}
            //else
            //{
            //    sResult = f_om_booking.get_Booking_Close(txt_B_REF_No.Text.Trim());
            //    if (sResult == "Y")
            //    {
            //        XtraMessageBox.Show("Booking Data Closed.    not Save...!   ", "[ DB Close ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        return;
            //    }
            //}

            ////=====
            //frmBookingOP_Save _frm = new frmBookingOP_Save(this);

            //_frm.txt_OP_Man.Text = Common.comVarUser_K_Name;
            //_frm.txt_CS_Man.Text = txt_FM_CS_Name.Text;
            //_frm.txt_B_REF_No.Text = txt_B_REF_No.Text.Trim();
            //_frm.txt_MBL_No.Text = cbo_MBL_No.Text.Trim();
            ////_frm.txt_MBL_No.Text = txt_MBL_No.Text.Trim();
            ////_frm.txt_HBL_No.Text = cbo_HBL_No.Text.Trim();

            //dt_2 = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim());
            //if (dt_2.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt_2.Rows.Count; i++)
            //    {
            //        _frm.cbo_HBL_No.Properties.Items.Add(dt_2.Rows[i]["HBL_NO"].ToString().Trim());
            //    }
            //    _frm.cbo_HBL_No.Text = dt_2.Rows[0]["HBL_NO"].ToString().Trim();
            //}

            //_frm.pop_Agent.Text = pop_POD_Agent.Text.Trim();
            //_frm.txt_Agent_Name.Text = txt_Agent_POD_Name.Text.Trim();
            //_frm.txt_Vessel.Text = txt_Vessel.Text.Trim();
            //_frm.txt_Voyage.Text = txt_Voyage.Text.Trim();
            //_frm.txt_Booking_No.Text = txt_Booking_No.Text.Trim();
            //_frm.txt_Port_1_FLTNo.Text = txt_Port_1_FLTNo.Text.Trim();
            //_frm.txt_C_Agent_1.Text = txt_C_Agent_1.Text.Trim();
            //_frm.txt_C_Agent_2.Text = txt_C_Agent_2.Text.Trim();
            //_frm.txt_C_Agent_3.Text = txt_C_Agent_3.Text.Trim();
            //_frm.txt_C_Agent_4.Text = txt_C_Agent_4.Text.Trim();
            //_frm.txt_C_Agent_5.Text = txt_C_Agent_5.Text.Trim();
            
            //// 2016-06-28 김도연 AIR Information
            //_frm.txt_Booking_No.Text = txt_Booking_No.Text.Trim();
            //_frm.pop_Port_1_From.Text = pop_Port_1_From.Text.Trim();
            //_frm.txt_Port_1_From_Name.Text = txt_Port_1_From_Name.Text.Trim();
            //_frm.pop_Port_1_To.Text = pop_Port_1_To.Text.Trim();
            //_frm.txt_Port_1_To_Name.Text = txt_Port_1_To_Name.Text.Trim();
            //_frm.txt_Port_1_FLTNo.Text = txt_Port_1_FLTNo.Text.Trim();
            //_frm.dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text.Trim();
            //_frm.txt_Port_1_ETD_Time.Text = txt_Port_1_ETD_Time.Text.Trim();
            //_frm.dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text.Trim();
            //_frm.txt_Port_1_ETA_Time.Text = txt_Port_1_ETA_Time.Text.Trim();

            //_frm.pop_Port_2_From.Text = pop_Port_2_From.Text.Trim();
            //_frm.txt_Port_2_From_Name.Text = txt_Port_2_From_Name.Text.Trim();
            //_frm.pop_Port_2_To.Text = pop_Port_2_To.Text.Trim();
            //_frm.txt_Port_2_To_Name.Text = txt_Port_2_To_Name.Text.Trim();
            //_frm.txt_Port_2_FLTNo.Text = txt_Port_2_FLTNo.Text.Trim();
            //_frm.dtm_Port_2_ETD.Text = dtm_Port_2_ETD.Text.Trim();
            //_frm.txt_Port_2_ETD_Time.Text = txt_Port_2_ETD_Time.Text.Trim();
            //_frm.dtm_Port_2_ETA.Text = dtm_Port_2_ETA.Text.Trim();
            //_frm.txt_Port_2_ETA_Time.Text = txt_Port_2_ETA_Time.Text.Trim();

            //_frm.pop_Port_3_From.Text = pop_Port_3_From.Text.Trim();
            //_frm.txt_Port_3_From_Name.Text = txt_Port_3_From_Name.Text.Trim();
            //_frm.pop_Port_3_To.Text = pop_Port_3_To.Text.Trim();
            //_frm.txt_Port_3_To_Name.Text = txt_Port_3_To_Name.Text.Trim();
            //_frm.txt_Port_3_FLTNo.Text = txt_Port_3_FLTNo.Text.Trim();
            //_frm.dtm_Port_3_ETD.Text = dtm_Port_3_ETD.Text.Trim();
            //_frm.txt_Port_3_ETD_Time.Text = txt_Port_3_ETD_Time.Text.Trim();
            //_frm.dtm_Port_3_ETA.Text = dtm_Port_3_ETA.Text.Trim();
            //_frm.txt_Port_3_ETA_Time.Text = txt_Port_3_ETA_Time.Text.Trim();

            //if (cbo_Ship_Method.Text == "OCEAN")
            //{
            //    _frm.dtm_S_ETD.Text = dtm_Port_1_ETD.Text; _frm.dtm_S_ETA.Text = dtm_Port_1_ETA.Text;

            //    _frm.txt_Vessel.Enabled = true; _frm.txt_Voyage.Enabled = true; _frm.txt_Vessel.BackColor = Color.White; _frm.txt_Voyage.BackColor = Color.White;
            //    _frm.dtm_S_ETD.Enabled = true; _frm.dtm_S_ETA.Enabled = true; _frm.dtm_S_ETD.BackColor = Color.White; ; _frm.dtm_S_ETA.BackColor = Color.White;
            //    _frm.txt_Booking_No.Enabled = true; _frm.txt_Booking_No.BackColor = Color.White;

            //    _frm.pop_Port_1_From.Enabled = false; _frm.pop_Port_1_To.Enabled = false;
            //    _frm.txt_Port_1_FLTNo.Enabled = false; _frm.txt_Port_1_FLTNo.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_1_ETD.Enabled = false; _frm.txt_Port_1_ETD_Time.Enabled = false; _frm.dtm_Port_1_ETD.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_1_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_1_ETA.Enabled = false; _frm.txt_Port_1_ETA_Time.Enabled = false; _frm.dtm_Port_1_ETA.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_1_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

            //    _frm.pop_Port_2_From.Enabled = false; _frm.pop_Port_2_To.Enabled = false;
            //    _frm.txt_Port_2_FLTNo.Enabled = false; _frm.txt_Port_2_FLTNo.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_2_ETD.Enabled = false; _frm.txt_Port_2_ETD_Time.Enabled = false; _frm.dtm_Port_2_ETD.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_2_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_2_ETA.Enabled = false; _frm.txt_Port_2_ETA_Time.Enabled = false; _frm.dtm_Port_2_ETA.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_2_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

            //    _frm.pop_Port_3_From.Enabled = false; _frm.pop_Port_3_To.Enabled = false;
            //    _frm.txt_Port_3_FLTNo.Enabled = false; _frm.txt_Port_3_FLTNo.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_3_ETD.Enabled = false; _frm.txt_Port_3_ETD_Time.Enabled = false; _frm.dtm_Port_3_ETD.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_3_ETD_Time.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_Port_3_ETA.Enabled = false; _frm.txt_Port_3_ETA_Time.Enabled = false; _frm.dtm_Port_3_ETA.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Port_3_ETA_Time.BackColor = Color.FromArgb(224, 224, 224);

            //    _frm.txt_C_Agent_1.Enabled = false; _frm.txt_C_Agent_1.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.txt_C_Agent_2.Enabled = false; _frm.txt_C_Agent_2.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.txt_C_Agent_3.Enabled = false; _frm.txt_C_Agent_3.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.txt_C_Agent_4.Enabled = false; _frm.txt_C_Agent_4.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.txt_C_Agent_5.Enabled = false; _frm.txt_C_Agent_5.BackColor = Color.FromArgb(224, 224, 224);

            //    _frm.cmd_Del_1.Enabled = false;
            //    _frm.cmd_Del_2.Enabled = false;
            //    _frm.cmd_Del_3.Enabled = false;
            //}
            //else
            //{
            //    _frm.dtm_Port_1_ETD.Text = dtm_Port_1_ETD.Text; _frm.txt_Port_1_ETD_Time.Text = txt_Port_1_ETD_Time.Text;
            //    _frm.dtm_Port_1_ETA.Text = dtm_Port_1_ETA.Text; _frm.txt_Port_1_ETA_Time.Text = txt_Port_1_ETA_Time.Text;

            //    _frm.dtm_Port_2_ETD.Text = dtm_Port_2_ETD.Text; _frm.txt_Port_2_ETD_Time.Text = txt_Port_2_ETD_Time.Text;
            //    _frm.dtm_Port_2_ETA.Text = dtm_Port_2_ETA.Text; _frm.txt_Port_2_ETA_Time.Text = txt_Port_2_ETA_Time.Text;

            //    _frm.dtm_Port_3_ETD.Text = dtm_Port_3_ETD.Text; 
            //    _frm.dtm_Port_3_ETA.Text = dtm_Port_3_ETA.Text;

            //    _frm.txt_Vessel.Enabled = false; _frm.txt_Voyage.Enabled = false; _frm.txt_Vessel.BackColor = Color.FromArgb(224, 224, 224); _frm.txt_Voyage.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.dtm_S_ETD.Enabled = false; _frm.dtm_S_ETA.Enabled = false; _frm.dtm_S_ETD.BackColor = Color.FromArgb(224, 224, 224); _frm.dtm_S_ETA.BackColor = Color.FromArgb(224, 224, 224);
            //    _frm.txt_Booking_No.Enabled = false; _frm.txt_Booking_No.BackColor = Color.FromArgb(224, 224, 224);

            //    _frm.pop_Port_1_From.Enabled = true; _frm.pop_Port_1_To.Enabled = true;
            //    _frm.txt_Port_1_FLTNo.Enabled = true; _frm.txt_Port_1_FLTNo.BackColor = Color.White;
            //    _frm.dtm_Port_1_ETD.Enabled = true; _frm.txt_Port_1_ETD_Time.Enabled = true; _frm.dtm_Port_1_ETD.BackColor = Color.White; _frm.txt_Port_1_ETD_Time.BackColor = Color.White;
            //    _frm.dtm_Port_1_ETA.Enabled = true; _frm.txt_Port_1_ETA_Time.Enabled = true; _frm.dtm_Port_1_ETA.BackColor = Color.White; _frm.txt_Port_1_ETA_Time.BackColor = Color.White;

            //    _frm.pop_Port_2_From.Enabled = true; _frm.pop_Port_2_To.Enabled = true;
            //    _frm.txt_Port_2_FLTNo.Enabled = true; _frm.txt_Port_2_FLTNo.BackColor = Color.White;
            //    _frm.dtm_Port_2_ETD.Enabled = true; _frm.txt_Port_2_ETD_Time.Enabled = true; _frm.dtm_Port_2_ETD.BackColor = Color.White; _frm.txt_Port_2_ETD_Time.BackColor = Color.White;
            //    _frm.dtm_Port_2_ETA.Enabled = true; _frm.txt_Port_2_ETA_Time.Enabled = true; _frm.dtm_Port_2_ETA.BackColor = Color.White; _frm.txt_Port_2_ETA_Time.BackColor = Color.White;

            //    _frm.pop_Port_3_From.Enabled = true; _frm.pop_Port_3_To.Enabled = true;
            //    _frm.txt_Port_3_FLTNo.Enabled = true; _frm.txt_Port_3_FLTNo.BackColor = Color.White;
            //    _frm.dtm_Port_3_ETD.Enabled = true; _frm.txt_Port_3_ETD_Time.Enabled = true; _frm.dtm_Port_3_ETD.BackColor = Color.White; _frm.txt_Port_3_ETD_Time.BackColor = Color.White;
            //    _frm.dtm_Port_3_ETA.Enabled = true; _frm.txt_Port_3_ETA_Time.Enabled = true; _frm.dtm_Port_3_ETA.BackColor = Color.White; _frm.txt_Port_3_ETA_Time.BackColor = Color.White; 

            //    _frm.txt_C_Agent_1.Enabled = true; _frm.txt_C_Agent_1.BackColor = Color.White;
            //    _frm.txt_C_Agent_2.Enabled = true; _frm.txt_C_Agent_2.BackColor = Color.White;
            //    _frm.txt_C_Agent_3.Enabled = true; _frm.txt_C_Agent_3.BackColor = Color.White;
            //    _frm.txt_C_Agent_4.Enabled = true; _frm.txt_C_Agent_4.BackColor = Color.White;
            //    _frm.txt_C_Agent_5.Enabled = true; _frm.txt_C_Agent_5.BackColor = Color.White;

            //    _frm.cmd_Del_1.Enabled = true;
            //    _frm.cmd_Del_2.Enabled = true;
            //    _frm.cmd_Del_3.Enabled = true;
            //}

            //_frm.txt_MBL_No.Focus();

            //_frm.Size = new System.Drawing.Size(766, 404);
            //_frm.ShowDialog();
            
        }

        private void pop_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_PIC_ID.Text == "")
            {
                txt_PIC_Name.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_1 = f_co_cust_1.get_SEQ_CUST1(pop_Cust_ID.Text.Trim(),pop_PIC_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_PIC_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                txt_Cust_TEL.Text = dt_1.Rows[0]["PIC_TEL"].ToString();
                txt_Cust_FAX.Text = dt_1.Rows[0]["PIC_FAX"].ToString();
                txt_Cust_EMail.Text = dt_1.Rows[0]["PIC_MAIL"].ToString();
                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_PIC_ID.Text = "";
                txt_PIC_Name.Text = "";
                txt_Cust_TEL.Text = "";
                txt_Cust_FAX.Text = "";
                txt_Cust_EMail.Text = "";
                //pop_UP.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_cust_1.get_Full_CUST1(pop_Cust_ID.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER PIC CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_CoLoad_Enter(object sender, EventArgs e)
        {
            //=====
            pop_CoLoad.Properties.PopupControl = pop_Help2;
        }

        private void pop_CoLoad_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_CoLoad.Text == "")
            {
                txt_CoLoad_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_CoLoad.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_CoLoad_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("Co-Load Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_CoLoad.Text = "";
                txt_CoLoad_Name.Text = "";
                //pop_Agent.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_CoLoad_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CO-LOAD");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ CO-LOAD CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void cmd_CBM_Click(object sender, EventArgs e)
        {
            //=====
            frmBooking_DIM_SI _frm = new frmBooking_DIM_SI(this);
            //_frm.Size = new System.Drawing.Size(513, 396);
            _frm.txt_B_REF_No.Text = txt_B_REF_No.Text;
            _frm.lbl_ShipType.Text = cbo_Ship_Method.Text;
            
            //if (cbo_Ship_Method.Text == "OCEAN")
            //{
            //    _frm.lbl_CBM_Total.Text = "CBM Total :";
            //    _frm.grd_CBM_Weight.ColumnEditName = "CBM";
            //}
            //else
            //{
            //    _frm.lbl_CBM_Total.Text = "Weight(KG) Total :";
            //    _frm.grd_CBM_Weight.Caption = "Weight(KG)";
            //}

            if (rad_Lock.Checked == true)
                _frm.lbl_Close.Text = "Close";
            else
                _frm.lbl_Close.Text = "";

            _frm.lbl_OP.Text = pop_FM_OP.Text;
            _frm.lbl_WriteBy.Text = txt_WriteBy.Text;
            _frm.ShowDialog();
        }

        private void cmd_Mail_0_Click(object sender, EventArgs e)
        {
            frmMail_Booking_Send_SI _frm_Booking = new frmMail_Booking_Send_SI(this);

            //=====
            string sREF_No = "", sCust_Name = "", sCust_ID = "";
            string sMail_Addr = "", sMail_Receiver = "";
            string sMail_CC = "", sSalesID = "";
            string sVessel = "", sVoyage = "";
            string sPOL = "", sPOD = "";
            string sLiner_Name = "", sCoload_Name = "", sCargo = "";
            string sDocu = "";
            string sUp_Place = "", sDown_Place = "", sPickUp_Place = "", sPickDown_Place = "";
            string sCntr_Qty = "", sBooking_NO = "", sPickUp_DT = "";
            string sPkg_Qty = "", sPkg_Unit = "", sG_WT = "", sC_WT = "";
            string sDimension = "";
            string sPickup_Pic = "", sPickup_Tel = "";
            string sPickDown_Pic = "", sPickDown_Tel = "";
            string sMAWB_No = "", sHAWB_No = "";
            string sShip_Method = "", sPort_1_From = "", sPort_2_From = "", sPort_3_From = "", sPort_1_To = "", 
                   sPort_2_To = "", sPort_3_To = "", sPort_1_FLT_NO = "", sPort_2_FLT_NO = "", sPort_3_FLT_NO = "", 
                   sPORT_2_ETD = "", sPORT_2_ETD_TIME = "", sPORT_2_ETA = "", sPORT_2_ETA_TIME = "", sPORT_3_ETD = "", 
                   sPORT_3_ETD_TIME = "", sPORT_3_ETA = "", sPORT_3_ETA_TIME = "";
            string sPORT_1_ETD = "", sPORT_1_ETD_TIME = "", sPORT_1_ETA = "", sPORT_1_ETA_TIME = "";
            string sCust_Nmae = "", sCust_Pic_Name = "";

            //=====
            sREF_No = txt_B_REF_No.Text.ToString().Trim();

            dt_1 = f_om_booking.get_Booking(sREF_No);
            if (dt_1.Rows.Count > 0)
            {
                sCust_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                sShip_Method = dt_1.Rows[0]["SHIP_METHOD"].ToString().Trim();
                
                if (sShip_Method == "S")
                {
                    //=====
                    sCust_Nmae = dt_1.Rows[0]["CUST_NAME"].ToString().Trim();
                    sCust_Pic_Name = dt_1.Rows[0]["CUST_PIC_NAME"].ToString().Trim();

                    sPOL = dt_1.Rows[0]["POL_NAME"].ToString().Trim();
                    sVessel = dt_1.Rows[0]["VESSEL"].ToString().Trim();
                    sVoyage = dt_1.Rows[0]["VOYAGE"].ToString().Trim();
                    sPOD = dt_1.Rows[0]["POD_NAME"].ToString().Trim();
                    sPORT_1_ETD = dt_1.Rows[0]["PORT_1_ETD"].ToString().Trim();


                    // ETD, ETA TIME 추가 2016 - 07 - 07
                    /*if (cbo_Ship_Method.Text == "AIR")
                    {
                        sPORT_1_ETD_TIME = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim();
                        sPORT_1_ETA_TIME = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim();
                    }*/

                    sPORT_1_ETA = dt_1.Rows[0]["PORT_1_ETA"].ToString().Trim();
                    sLiner_Name = dt_1.Rows[0]["CARRIER_NAME"].ToString().Trim();

                    sCoload_Name = dt_1.Rows[0]["COLOAD_NAME"].ToString().Trim();

                    sCargo = dt_1.Rows[0]["CARGO_C_TM"].ToString().Trim();
                    sDocu = dt_1.Rows[0]["DOCU_C_TM"].ToString().Trim();
                    sUp_Place = dt_1.Rows[0]["UP_PLACE"].ToString().Trim();
                    sDown_Place = dt_1.Rows[0]["DOWN_PLACE"].ToString().Trim();

                    sCntr_Qty = dt_1.Rows[0]["CNTR_QTY"].ToString().Trim();
                    sBooking_NO = dt_1.Rows[0]["BOOKING_NO"].ToString().Trim();
                    sPickUp_DT = dt_1.Rows[0]["PICKUP_TM"].ToString().Trim();

                    sPickup_Pic = dt_1.Rows[0]["PICKUP_PIC"].ToString().Trim();
                    sPickup_Tel = dt_1.Rows[0]["PICKUP_TEL"].ToString().Trim();
                    sPickUp_Place = dt_1.Rows[0]["PICKUP_PLACE"].ToString().Trim();

                    sPickDown_Pic = dt_1.Rows[0]["BRING_PIC"].ToString().Trim();
                    sPickDown_Tel = dt_1.Rows[0]["BRING_TEL"].ToString().Trim();
                    sPickDown_Place = dt_1.Rows[0]["BRING_PLACE"].ToString().Trim();

                    sPkg_Qty = dt_1.Rows[0]["pkg_qty"].ToString().Trim();
                    sPkg_Unit = dt_1.Rows[0]["pkg_unit"].ToString().Trim();
                    if (sPkg_Unit != "") sPkg_Unit += "/";


                    sG_WT = dt_1.Rows[0]["g_wt"].ToString().Trim();
                    if (sG_WT != "") sG_WT += "KGS/";

                    sC_WT = dt_1.Rows[0]["c_wt"].ToString().Trim();
                    if (sC_WT != "") sC_WT += "KGS/";

                    sDimension = dt_1.Rows[0]["dimension"].ToString().Trim();
                    if (sDimension != "") sDimension += "CBM/";
                }
                else if (sShip_Method == "A")
                {
                    //=====
                    sCust_Nmae = dt_1.Rows[0]["CUST_NAME"].ToString().Trim();
                    sCust_Pic_Name = dt_1.Rows[0]["CUST_PIC_NAME"].ToString().Trim();

                    sMAWB_No = dt_1.Rows[0]["MBL_NO"].ToString().Trim();
                    sHAWB_No = dt_1.Rows[0]["HBL_NO"].ToString().Trim();
                    sPort_1_From=dt_1.Rows[0]["PORT_1_D_CODE"].ToString().Trim();
                    sPort_2_From=dt_1.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                    sPort_3_From=dt_1.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                    sPort_1_To = dt_1.Rows[0]["PORT_1_A_CODE"].ToString().Trim();
                    sPort_2_To = dt_1.Rows[0]["PORT_2_A_CODE"].ToString().Trim();
                    sPort_3_To = dt_1.Rows[0]["PORT_3_A_CODE"].ToString().Trim();
                    sPort_2_From = dt_1.Rows[0]["PORT_2_D_CODE"].ToString().Trim();
                    sPort_3_From = dt_1.Rows[0]["PORT_3_D_CODE"].ToString().Trim();
                    sPort_1_FLT_NO=dt_1.Rows[0]["FLT_NO_1"].ToString().Trim();
                    sPort_2_FLT_NO=dt_1.Rows[0]["FLT_NO_2"].ToString().Trim();
                    sPort_3_FLT_NO=dt_1.Rows[0]["FLT_NO_3"].ToString().Trim();

                    sPORT_1_ETD=dt_1.Rows[0]["port_1_etd"].ToString().Trim();
                    if (sPORT_1_ETD!="")
                    {
                        sPORT_1_ETD = dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_1_etd"].ToString().Trim().Substring(6, 2); 
                    }

                    sPORT_1_ETA=dt_1.Rows[0]["port_1_eta"].ToString().Trim();
                    if (sPORT_1_ETA!="")
                    {
                        sPORT_1_ETA = dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_1_eta"].ToString().Trim().Substring(6, 2); 
                    }

                    sPORT_1_ETD_TIME = dt_1.Rows[0]["PORT_1_ETD_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_1_ETD_TIME != "")
                    {
                        sPORT_1_ETD_TIME = sPORT_1_ETD_TIME.Substring(0, 2) + ":" + sPORT_1_ETD_TIME.Substring(2, 2);
                    }

                    sPORT_1_ETA_TIME = dt_1.Rows[0]["PORT_1_ETA_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_1_ETA_TIME != "")
                    {
                        sPORT_1_ETA_TIME = sPORT_1_ETA_TIME.Substring(0, 2) + ":" + sPORT_1_ETA_TIME.Substring(2, 2);
                    }

                    //2
                    sPORT_2_ETD = dt_1.Rows[0]["port_2_etd"].ToString().Trim();
                    if (sPORT_2_ETD != "")
                    {
                        sPORT_2_ETD = dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_2_etd"].ToString().Trim().Substring(6, 2);
                    }

                    sPORT_2_ETA = dt_1.Rows[0]["port_2_eta"].ToString().Trim();
                    if (sPORT_2_ETA != "")
                    {
                        sPORT_2_ETA = dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_2_eta"].ToString().Trim().Substring(6, 2);
                    }

                    sPORT_2_ETD_TIME = dt_1.Rows[0]["PORT_2_ETD_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_2_ETD_TIME != "")
                    {
                        sPORT_2_ETD_TIME = sPORT_2_ETD_TIME.Substring(0, 2) + ":" + sPORT_2_ETD_TIME.Substring(2, 2);
                    }

                    sPORT_2_ETA_TIME = dt_1.Rows[0]["PORT_2_ETA_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_2_ETA_TIME != "")
                    {
                        sPORT_2_ETA_TIME = sPORT_2_ETA_TIME.Substring(0, 2) + ":" + sPORT_2_ETA_TIME.Substring(2, 2);
                    }

                    //3
                    sPORT_3_ETD = dt_1.Rows[0]["port_3_etd"].ToString().Trim().Replace("_","");
                    if (sPORT_3_ETD != "")
                    {
                        sPORT_3_ETD = dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_3_etd"].ToString().Trim().Substring(6, 2);
                    }

                    sPORT_3_ETA = dt_1.Rows[0]["port_3_eta"].ToString().Trim();
                    if (sPORT_3_ETA != "")
                    {
                        sPORT_3_ETA = dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(0, 4) + "-" +
                                      dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(4, 2) + "-" +
                                      dt_1.Rows[0]["port_3_eta"].ToString().Trim().Substring(6, 2);
                    }

                    sPORT_3_ETD_TIME = dt_1.Rows[0]["PORT_3_ETD_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_3_ETD_TIME != "")
                    {
                        sPORT_3_ETD_TIME = sPORT_3_ETD_TIME.Substring(0, 2) + ":" + sPORT_3_ETD_TIME.Substring(2, 2);
                    }

                    sPORT_3_ETA_TIME = dt_1.Rows[0]["PORT_3_ETA_TIME"].ToString().Trim().Replace("_", "");
                    if (sPORT_3_ETA_TIME != "")
                    {
                        sPORT_3_ETA_TIME = sPORT_3_ETA_TIME.Substring(0, 2) + ":" + sPORT_3_ETA_TIME.Substring(2, 2);
                    }
                }
            }
            dt_1.Dispose();

            //=====
            if (sCust_ID != "" && sCust_ID != null)
            {
                //===== 고객 전달 Mail 
                dt_1 = f_co_cust_1.get_CUST_1(sCust_ID);

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    sMail_Addr = dt_1.Rows[i]["PIC_MAIL"].ToString().Trim();
                    sMail_Receiver = dt_1.Rows[i]["PIC_NAME"].ToString().Trim();
                    if (sMail_Addr != "")
                        _frm_Booking.lst_Receiver.Items.Add("[" + sMail_Receiver + "] " + sMail_Addr);
                }
                dt_1.Dispose();

                //===== FORMAN 영업사운 mail
                dt_1 = f_co_customer.get_Customer(sCust_ID);
                if (dt_1.Rows.Count > 0)
                {
                    sCust_Name = dt_1.Rows[0]["CUST_ENAME"].ToString().Trim();
                    sSalesID = dt_1.Rows[0]["SALESMAN"].ToString().Trim();
                }
                dt_1.Dispose();

                dt_1 = f_co_user.Get_USER(sSalesID);
                if (dt_1.Rows.Count > 0)
                    sMail_CC = dt_1.Rows[0]["EMAIL"].ToString().Trim();

                dt_1.Dispose();

                if (Common.comVarUserEMail != "")
                    _frm_Booking.lst_CC.Items.Add("[" + Common.comVarUser_K_Name + "] " + Common.comVarUserEMail);

                if (sMail_CC != "" && sMail_CC != null)
                    _frm_Booking.lst_CC.Items.Add("[" + sSalesID + "] " + sMail_CC);


                //=====
                _frm_Booking.lbl_B_REF_No.Text = sREF_No;
                _frm_Booking.lbl_CUST_ID.Text = sCust_ID;
                _frm_Booking.lbl_CUST_Name.Text = sCust_Name;
                _frm_Booking.lbl_Mail_Type.Text = "Mail_0";
                _frm_Booking.lbl_Ship_Type.Text = sShip_Method;

                //=====
                _frm_Booking.txt_SHIPPER.Text = sCust_Nmae;
                _frm_Booking.txt_PIC.Text = sCust_Pic_Name;

                if (sShip_Method == "S")
                {
                    //=====
                    _frm_Booking.txt_POL_POD.Text = sPOL + " - " + sPOD;
                    _frm_Booking.txt_VESSEL_NAME.Text = sVessel + " / " + sVoyage;

                    //===== LINER OR COLOAD DATA EXIST
                    if (sLiner_Name != "")
                    {
                        _frm_Booking.txt_LINE.Text = sLiner_Name;
                    }
                    else if (sCoload_Name != "")
                    {
                        _frm_Booking.txt_LINE.Text = sCoload_Name;
                    }
                    else
                    {
                        _frm_Booking.txt_LINE.Text = "";
                    }

                    _frm_Booking.txt_Subject.Text = "[ FORMAN SHIPPING ] Booking Information";

                    if (cbo_Ship_Method.Text == "OCEAN" && rad_FCL.Checked == true) _frm_Booking.txt_SIZE_QTY.Text = sCntr_Qty;
                    else _frm_Booking.txt_SIZE_QTY.Text = sPkg_Qty + sPkg_Unit + sDimension + sG_WT + sC_WT;

                    // 2016 - 06 - 23 김도연 Document Date Time, Cargo Date Time 수정
                    if (sDocu.Length <= 8)
                        _frm_Booking.txt_DOC.Text = Common.convert_8_DateTime(sDocu);
                    else
                        _frm_Booking.txt_DOC.Text = Common.convert_Full_DateTime(sDocu);

                    if (sCargo.Length <= 8)
                        _frm_Booking.txt_CARGO.Text = Common.convert_8_DateTime(sCargo);
                    else
                        _frm_Booking.txt_CARGO.Text = Common.convert_Full_DateTime(sCargo);

                    // ETD, ETA TIME 추가 (AIR인경우) 2016 - 07 - 07
                    /*if (cbo_Ship_Method.Text == "AIR")
                    {
                        _frm_Booking.txt_ETD.Text = Common.convert_Full_DateTime(sPORT_1_ETD + sPORT_1_ETD_TIME);
                        _frm_Booking.txt_ETA.Text = Common.convert_Full_DateTime(sPORT_1_ETA + sPORT_1_ETA_TIME);
                    }
                    else
                    {
                        _frm_Booking.txt_ETD.Text = Common.convert_8_DateTime(sPORT_1_ETD);
                        _frm_Booking.txt_ETA.Text = Common.convert_8_DateTime(sPORT_1_ETA);
                    }*/
                    _frm_Booking.txt_ETD.Text = Common.convert_8_DateTime(sPORT_1_ETD);
                    _frm_Booking.txt_ETA.Text = Common.convert_8_DateTime(sPORT_1_ETA);

                    

                    _frm_Booking.txt_BOOKING_NO.Text = sBooking_NO;

                    // 2016 - 06 - 23 김도연 Pickup Date Time 수정
                    if (sPickUp_DT.Length <= 8)
                        _frm_Booking.txt_DATE.Text = Common.convert_8_DateTime(sPickUp_DT);
                    else
                        _frm_Booking.txt_DATE.Text = Common.convert_Full_DateTime(sPickUp_DT);

                    _frm_Booking.txt_UP_PLACE.Text = sUp_Place;
                    _frm_Booking.txt_Up_Addr.Text = sPickUp_Place;
                    _frm_Booking.txt_Pick.Text = sPickup_Pic + "/" + sPickup_Tel;
                    //_frm_Booking.txt_PLACE.Text = sPickUp_Place;
                    
                    _frm_Booking.txt_Custom_3.Text = sDown_Place;
                    _frm_Booking.txt_Custom_2.Text = sPickDown_Place;
                    _frm_Booking.txt_Custom_4.Text = sPickDown_Pic + "/" + sPickDown_Tel;

                    
                }
                else if (sShip_Method == "A")
                {
                    _frm_Booking.txt_Subject.Text = "[ FORMAN SHIPPING ] Flight Schedule";
                    _frm_Booking.labelControl32.Text = "MAWB NO";
                    _frm_Booking.txt_POL_POD.Text = sMAWB_No;
                    _frm_Booking.labelControl14.Text = "HAWB NO";
                    _frm_Booking.txt_LINE.Text = sHAWB_No;
                    _frm_Booking.lbl_Vessel_FLT.Text = "FROM 1";
                    _frm_Booking.txt_VESSEL_NAME.Text = sPort_1_From;
                    _frm_Booking.labelControl15.Text = "TO 1";
                    _frm_Booking.txt_SIZE_QTY.Text = sPort_1_To;
                    _frm_Booking.labelControl6.Text = "";
                    _frm_Booking.labelControl12.Text = "FLT NO 1";
                    _frm_Booking.txt_DOC.Text = sPort_1_FLT_NO;
                    _frm_Booking.labelControl16.Text = "";
                    

                    _frm_Booking.labelControl13.Text = "ETD 1";
                    if (sPORT_1_ETD_TIME == "")
                    {
                        _frm_Booking.txt_CARGO.Text = sPORT_1_ETD;
                    }
                    else
                    {
                        _frm_Booking.txt_CARGO.Text = sPORT_1_ETD + "/" + sPORT_1_ETD_TIME;
                    }
                    
                    _frm_Booking.labelControl17.Text = "ETA 1";
                    if (sPORT_1_ETA_TIME == "")
                    {
                        _frm_Booking.txt_ETA.Text = sPORT_1_ETA;
                    }
                    else
                    {
                        _frm_Booking.txt_ETA.Text = sPORT_1_ETA + "/" + sPORT_1_ETA_TIME;
                    }

                    _frm_Booking.labelControl18.Text = "FROM 2";
                    _frm_Booking.txt_BOOKING_NO.Text = sPort_2_From;
                    _frm_Booking.lab_Custom_1.Text = "TO 2";
                    _frm_Booking.txt_Custom_1.Text = sPort_2_To;
                    _frm_Booking.labelControl19.Text = "";
                    _frm_Booking.labelControl20.Text = "FLT NO 2";
                    _frm_Booking.txt_DATE.Text = sPort_2_FLT_NO;
                    _frm_Booking.labelControl22.Text = "";

                    _frm_Booking.labelControl21.Text = "ETD 2";
                    if (sPORT_2_ETD_TIME=="")
                    {
                        _frm_Booking.txt_UP_PLACE.Text = sPORT_2_ETD;
                    }
                    else
                    {
                        _frm_Booking.txt_UP_PLACE.Text = sPORT_2_ETD + "/" + sPORT_2_ETD_TIME;
                    }
                    
                    _frm_Booking.labelControl23.Text = "ETA 2";
                    if (sPORT_2_ETA_TIME == "")
                    {
                        _frm_Booking.txt_Up_Addr.Text = sPORT_2_ETA;
                    }
                    else
                    {
                        _frm_Booking.txt_Up_Addr.Text = sPORT_2_ETA + "/" + sPORT_2_ETA_TIME;
                    }

                    _frm_Booking.labelControl7.Text = "FROM 3";
                    _frm_Booking.txt_Pick.Text = sPort_3_From;
                    _frm_Booking.lab_Custom_2.Text = "TO 3";
                    _frm_Booking.txt_Custom_2.Text = sPort_3_To;
                    _frm_Booking.lab_Custom_3.Text = "FLT NO 3";
                    _frm_Booking.txt_Custom_3.Text = sPort_3_FLT_NO;

                    _frm_Booking.lab_Custom_4.Text = "ETD 3";
                    if (sPORT_3_ETD_TIME == "")
                    {
                        _frm_Booking.txt_Custom_4.Text = sPORT_3_ETD;
                    }
                    else
                    {
                        _frm_Booking.txt_Custom_4.Text = sPORT_3_ETD + "/" + sPORT_3_ETD_TIME;
                    }
                    
                    _frm_Booking.lab_Custom_5.Text = "ETA 3";
                    if (sPORT_3_ETA_TIME == "")
                    {
                        _frm_Booking.txt_Custom_5.Text = sPORT_3_ETA;
                    }
                    else
                    {
                        _frm_Booking.txt_Custom_5.Text = sPORT_3_ETA + "/" + sPORT_3_ETA_TIME;
                    }

                    _frm_Booking.lab_Custom_1.Visible = true;
                    _frm_Booking.lab_Custom_2.Visible = true;
                    _frm_Booking.lab_Custom_3.Visible = true;
                    _frm_Booking.lab_Custom_4.Visible = true;
                    _frm_Booking.lab_Custom_5.Visible = true;
                    _frm_Booking.txt_Custom_1.Visible = true;
                    _frm_Booking.txt_Custom_2.Visible = true;
                    _frm_Booking.txt_Custom_3.Visible = true;
                    _frm_Booking.txt_Custom_4.Visible = true;
                    _frm_Booking.txt_Custom_5.Visible = true;

                    _frm_Booking.labelControl14.Location = new Point(317, 52);  // HAWB
                    _frm_Booking.labelControl15.Location = new Point(345, 72);  // TO
                    _frm_Booking.labelControl12.Location = new Point(81, 92);   // FLT NO
                    _frm_Booking.labelControl13.Location = new Point(99, 112);  // ETD
                    _frm_Booking.labelControl17.Location = new Point(340, 112); // ETA

                    _frm_Booking.labelControl18.Location = new Point(91, 132);  // FROM 2
                    _frm_Booking.lab_Custom_1.Location = new Point(345, 133);   // TO 2
                    _frm_Booking.labelControl20.Location = new Point(82, 152);  // FLT NO 2
                    _frm_Booking.labelControl21.Location = new Point(100, 172); // ETD 2
                    _frm_Booking.labelControl23.Location = new Point(339, 172); // ETA 2

                    _frm_Booking.labelControl7.Location = new Point(92, 194);   // FROM 3
                    _frm_Booking.lab_Custom_2.Location = new Point(345, 193);   // TO 3
                    _frm_Booking.lab_Custom_3.Location = new Point(82, 214);    // FLT NO 3
                    _frm_Booking.lab_Custom_4.Location = new Point(100, 235);   // ETD 3
                    _frm_Booking.lab_Custom_5.Location = new Point(339, 234);   // ETA 3
                }

                //=====
                _frm_Booking.Size = new System.Drawing.Size(677, 653);
                _frm_Booking.ShowDialog();
            }
        }

        private void chk_Booking_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_Mail_0.Checked == true)
                pnl_Booking.Visible = true;
            else
                pnl_Booking.Visible = false;
            //=====
            if (txt_J_B_REF_No.Text.Trim() != "") cmd_DB_Sync.Visible = true;
        }

        private void pop_Truck_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck_PIC_ID.Properties.PopupControl = pop_Help3;
        }

        private void pop_Truck_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck_PIC_ID.Text == "")
            {
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                //pop_Clearance.Focus();
                return;
            }

            //=====
            dt_1 = f_co_cust_1.get_SEQ_CUST1(pop_Truck.Text.Trim(), pop_Truck_PIC_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Truck_PIC_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                txt_Truck_PIC_Email.Text = dt_1.Rows[0]["PIC_MAIL"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Trucker PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Truck_PIC_ID.Text = "";
                txt_Truck_PIC_Name.Text = "";
                txt_Truck_PIC_Email.Text = "";
                //pop_Truck.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Truck_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_cust_1.get_Full_CUST1(pop_Truck.Text.Trim());
            grd_Help3_View.Columns[0].FieldName = "seq";
            grd_Help3_View.Columns[1].FieldName = "pic_name";
            grd_Help3_View.Columns[2].FieldName = "pic_mail";
            grd_Help3.DataSource = dt_1;

            lbl_Truck_Title.Text = "[ TRUCKER PIC CODE ]";
            txt_Truck_DESC.Text = "";
            txt_Truck_DESC.Focus();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys key = keyData;

            switch (key)
            {
                case Keys.F3:
                    if ((keyData) != 0)
                    {
                        cmd_Save_Click(null,null);
                        return true;
                    }
                    break;
                case Keys.F4:
                    if ((keyData) != 0)
                    {
                        cmd_Delete_Click(null, null);
                        return true;
                    }
                    break;
                case Keys.F5:
                    if ((keyData) != 0)
                    {
                        frmBooking_Clear();
                    }
                    break;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void txt_Profit_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                //=====
                e.Handled = true;
                string temp1 = null;

                if (txt_Profit.Text == "")
                    txt_Profit.Text = "0";

                //=====
                temp1 = (Convert.ToDouble(txt_Profit.Text)).ToString();
                txt_Profit.Text = string.Format("{0:#,###}", double.Parse(temp1));

            }
        }

        private void pop_POL_Agent_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL_Agent.Properties.PopupControl = pop_Help2;
        }

        private void pop_POL_Agent_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL_Agent.Text == "")
            {
                txt_Agent_POL_Name.Text = "";
                //pop_Item.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_POL_Agent.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Agent_POL_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Item.Focus();
            }
            else
            {
                XtraMessageBox.Show("Carrier / Co-Load Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POL_Agent.Text = "";
                txt_Agent_POL_Name.Text = "";
                //pop_Agent.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";


            dt_1.Dispose();
        }

        private void pop_POL_Agent_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "AGENT");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_ename";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ POL AGENT CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
                make_Print_PDF("PRINT");
            else
                make_AIR_Print_PDF("PRINT");
        }

        private void barButtonItem2_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            if (txt_B_REF_No.Text == "" || txt_Cust_Name.Text == "") return;

            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
                make_Schedule_PDF("PRINT");
        }

        private void make_Schedule_PDF(string sFlag)
        {
            //=====
            BookingSchedule_SEA rp = new BookingSchedule_SEA();
            Booking_CNTR_SEAL_NO cn = new Booking_CNTR_SEAL_NO();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            string sPickup_Date = "", sPickup_Time = "";

            ////===== 디와이엠 솔루션 제외
            //if ( pop_Cust_ID.Text.Trim() == "DAE140")
            //{
            //    rp.xr_CUST_Name.Text = "";
            //    if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = "";

            //    rp.xr_receive_bar.Text = "";
            //    rp.xr_CUST_PIC_ID.Text = "";
            //    rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
            //    rp.xr_pol_name.Text = txt_POL_Name.Text.Trim().Substring(0, 5);
            //    rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();
            //}
            //else
            //{
                rp.xr_CUST_Name.Text = "";
                if (txt_Cust_Name.Text.Trim() != "") rp.xr_CUST_Name.Text = txt_Cust_Name.Text.Trim();

                rp.xr_CUST_PIC_ID.Text = txt_PIC_Name.Text.Trim();

                //=====
                if (pop_FM_CS.Text != "")
                {
                    dt_1 = f_co_user.Get_USER(pop_FM_CS.Text);
                    if (dt_1.Rows.Count > 0)
                        rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim() + " (Direct : " + dt_1.Rows[0]["TEL"].ToString().Trim() + ")";

                    dt_1.Dispose();
                }
                else
                {
                    rp.xr_fm_cs_name.Text = txt_FM_CS_Name.Text.Trim();
                }

                rp.xr_pol_name.Text = txt_POL_Name.Text.Trim();
                rp.xr_pod_name.Text = txt_POD_Name.Text.Trim();

            //}

            rp.xr_booking_no.Text = txt_Booking_No.Text.Trim();

            if (rad_FCL.Checked == true) rp.xr_carrier_name.Text = txt_Carr_Name.Text.Trim();
            if (rad_LCL.Checked == true) rp.xr_carrier_name.Text = txt_CoLoad_Name.Text.Trim();


            rp.xr_cntr_qty.Text = txt_CNTR_QTY.Text.Trim();

            if (txt_Voyage.Text.Trim() == "")
                rp.xr_Vessel_Voyage.Text = "";
            else
                rp.xr_Vessel_Voyage.Text = txt_Vessel.Text.Trim() + " " + txt_Voyage.Text.Trim();

            if (dtm_Port_1_ETD.Text.Trim() != "")
            {
                if (dtm_Port_1_ETD.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_etd.Text = dtm_Port_1_ETD.Text.Trim().Substring(5, 5);
            }

            if (dtm_Port_1_ETA.Text.Trim() != "")
            {
                if (dtm_Port_1_ETA.Text.Trim().Substring(0, 1) == "_")
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Replace("-", "").Replace("_", "");
                else
                    rp.xr_port_1_eta.Text = dtm_Port_1_ETA.Text.Trim().Substring(5, 5);
            }

            rp.xr_cargo_c_tm.Text = dtm_Cargo_C_TM.Text.Trim().Substring(5, 5) + " " + txt_Cargo_Close_Time.Text.Trim();
            rp.xr_docu_c_tm.Text = dtm_DOCU_C_TM.Text.Trim().Substring(5, 5) + " " + txt_Doc_Close_Time.Text.Trim();

            // 2016-06-08 김도연 Up Place           
            if (txt_Up_Name.Text.Trim() != "")
            {
                int iIndex = txt_Up_Name.Text.Trim().IndexOf("/");
                if (txt_Up_Name.Text.Trim().IndexOf("/") != -1)
                {
                    string sCode = txt_Up_Name.Text.Trim().Substring(0, iIndex);
                    string sName = txt_Up_Name.Text.Trim().Substring(iIndex).Replace("/", "");

                    rp.xr_up_place.Text = pop_UP.Text.Trim() + "   " + sName + "   장치장코드 : " + sCode;
                }
                else
                {
                    rp.xr_up_place.Text = txt_Up_Name.Text.Trim();
                }
            }
            else
                rp.xr_up_place.Text = "";

            // 2016-06-08 김도연 Down Place
            if (txt_Down_Name.Text.Trim() != "")
            {
                int iIndex = txt_Down_Name.Text.Trim().IndexOf("/");
                string sCode = txt_Down_Name.Text.Trim().Substring(0, iIndex);
                string sName = txt_Down_Name.Text.Trim().Substring(iIndex).Replace("/", "");

                rp.xr_down_place.Text = "";
                if (txt_Down_Name.Text.Trim() != "") rp.xr_down_place.Text = pop_Down.Text.Trim() + "   " + sName + "   장치장코드 : " + sCode;
            }
            else
                rp.xr_down_place.Text = "";

            // 2016-06-08 김도연 CNEE 
            //if (txt_Cnee_Name.Text.Trim() != "")
            //{
            //    rp.xr_cnee_code.Text = txt_Cnee_Name.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_CNEE_Title.Text = "";
            //    rp.xr_cnee_code.Text = "";
            //}
            // 2016-06-08 김도연 P/O Number
            //if (txt_PO_No.Text.Trim() != "")
            //{
            //    rp.xr_po_number.Text = txt_PO_No.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_PO_Title.Text = "";
            //    rp.xr_po_number.Text = "";
            //}

            // 2016-06-08 김도연 Invoice Number
            //if (txt_Inv_Number.Text.Trim() != "")
            //{
            //    rp.xr_invoice_number.Text = txt_Inv_Number.Text.Trim();
            //}
            //else
            //{
            //    rp.xr_Invoice_Title.Text = "";
            //    rp.xr_invoice_number.Text = "";
            //}

            //===== work List
            sPickup_Date = dtm_Pickup_TM.Text;
            sPickup_Time = txt_Pickup_Time.Text;

            if (sPickup_Date.Trim().Replace("_", "").Replace("-", "") != "" &&
                sPickup_Time.Trim().Replace(":", "").Replace("_", "") == "")
            {
                rp.xr_work_1.Text = sPickup_Date + "\r\n" + txt_Work_1.Text + "\r\n" + txt_Work_2.Text + "\r\n" + txt_Work_3.Text;
            }
            else if (sPickup_Date.Trim().Replace("_", "").Replace("-", "") != "" &&
                     sPickup_Time.Trim().Replace("_", "").Replace(":", "") != "")
            {
                rp.xr_work_1.Text = sPickup_Date + " " + sPickup_Time + "\r\n" + txt_Work_1.Text + "\r\n" + txt_Work_2.Text + "\r\n" + txt_Work_3.Text;
            }
            else
            {
                rp.xr_work_1.Text = txt_Work_1.Text + "\r\n" + txt_Work_2.Text + "\r\n" + txt_Work_3.Text;
            }

            //===== REMARK
            rp.xr_remark.Text = "";
            if (mom_Remark.Text != "")
                rp.xr_remark.Text = mom_Remark.Text;

            //rp.xr_remark.Text = "";
            //if (txt_Remark_1.Text != "")
            //    rp.xr_remark.Text = txt_Remark_1.Text;
            //if (txt_Remark_2.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_2.Text;
            //if (txt_Remark_3.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_3.Text;
            //if (txt_Remark_4.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_4.Text;
            //if (txt_Remark_5.Text != "")
            //    rp.xr_remark.Text = rp.xr_remark.Text + "\r\n" + txt_Remark_5.Text;

            //===== 운송사
            if (txt_Truck_Name.Text != "")
                rp.xr_trucker_name.Text = txt_Truck_Name.Text;
            else
                rp.xr_trucker_name.Text = "";

            // 2016-06-08 김도연 Booking Ref No
            if (txt_B_REF_No.Text.Trim() != "") rp.xr_ref_no.Text = txt_B_REF_No.Text.Trim();
            else rp.xr_ref_no.Text = "";

            //=====
            if (sFlag == "PRINT")
            {
                rp.ShowPreview();
            }

            if (sFlag == "PDF")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.pdf|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToPdf(dlg.FileName + ".pdf");
                    Application.DoEvents();
                    XtraMessageBox.Show("PDF File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                //dlg.FileName = "Booking_Note" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
                dlg.FileName = "Booking_Note_" + txt_B_REF_No.Text.Trim();
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void make_Print_PCL_BN_DOS()
        {

            DataTable dt_user = new DataTable();
            
            //=====
            string sPickupTemp = null;
            string sUser_Tel = null, sUser_Fax = null;

            //=====
            FCL_BookingNote_DOS_C rp = new FCL_BookingNote_DOS_C();
            //Booking_CNTR_SEAL_NO cn = new Booking_CNTR_SEAL_NO();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            dt_user = f_co_user.get_USER(pop_FM_CS.Text, null, null, "USER_ID");

            rp.xr_Ref_No.Text = txt_B_REF_No.Text.Trim();
            rp.xr_Print_Date.Text = Common.GetSystemDate().Substring(0, 4) + "-" + Common.GetSystemDate().Substring(4, 2) + "-" + Common.GetSystemDate().Substring(6, 2);

            // Trucker 체크 [2016.06.07 박정호]
            if (txt_Truck_PIC_Name.Text.Trim() == "" && txt_Truck_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = "";
            }
            else if (txt_Truck_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = txt_Truck_PIC_Name.Text.Trim();

            }
            else if (txt_Truck_PIC_Name.Text.Trim() == "")
            {
                rp.xr_Trucker.Text = txt_Truck_Name.Text.Trim();
            }
            else
            {
                rp.xr_Trucker.Text = txt_Truck_PIC_Name.Text.Trim() + " / " + txt_Truck_Name.Text.Trim();
            }

            sUser_Tel = Common.comVarUser_TEL;
            sUser_Fax = Common.comVarUser_Fax;

            if (sUser_Tel.Trim() == "" && sUser_Fax.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name;
            else if (sUser_Fax.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    T." + Common.comVarUser_TEL;
            else if (sUser_Tel.Trim() == "")
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    F." + Common.comVarUser_Fax;
            else
                rp.xr_FM_CS_Name.Text = Common.comVarUser_K_Name + "    T." + Common.comVarUser_TEL + "    F." + Common.comVarUser_Fax;

            rp.xr_Pickup.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();

            // TEL, PIC 체크(담당자,연락처) [2016.06.07 박정호]
            if (txt_Place_PIC.Text.Trim() == "" && txt_Place_TEL.Text.Trim() == "")
            {
                sPickupTemp = "";
            }
            else if (txt_Place_TEL.Text.Trim() == "")
            {
                sPickupTemp = txt_Place_PIC.Text.Trim();
            }
            else if (txt_Place_PIC.Text.Trim() == "")
            {
                sPickupTemp = txt_Place_TEL.Text.Trim();
            }
            else
            {
                sPickupTemp = " \n" + txt_Place_PIC.Text.Trim() + " / " + txt_Place_TEL.Text.Trim();
            }

            rp.xr_Place.Text = "픽업장소 : " + txt_Place_Addr.Text.Trim() + sPickupTemp;

            if (pop_Carr.Text.Trim() != "")
            {
                rp.xr_Carr_Name.Text = pop_Carr.Text.Trim() + " / " + txt_Carr_Name.Text.Trim();
            }
            
            rp.xr_Booking_No.Text = txt_Booking_No.Text.Trim();

            // Up Place 체크( [2016.06.07 박정호]
            if (pop_UP.Text.Trim() == "")
            {
                rp.xr_Up_Name.Text = "";
            }
            else
            {
                rp.xr_Up_Name.Text = pop_UP.Text.Trim() + " / " + txt_Up_Name.Text.Trim();
            }

            // Down Place 체크 [2016.06.07 박정호]
            if (pop_Down.Text.Trim() == "")
            {
                rp.xr_Down_Name.Text = "";
            }
            else
            {
                rp.xr_Down_Name.Text = pop_Down.Text.Trim() + " / " + txt_Down_Name.Text.Trim();
            }

            // Vsl & Voy 체크 [2016.06.07 박정호]
            if (txt_Vessel.Text.Trim() == "" && txt_Voyage.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = "";
            }
            else if (txt_Voyage.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = txt_Vessel.Text.Trim();

            }
            else if (txt_Vessel.Text.Trim() == "")
            {
                rp.xr_Vsl_Voy.Text = txt_Voyage.Text.Trim();
            }
            else
            {
                rp.xr_Vsl_Voy.Text = txt_Vessel.Text.Trim() + " / " + txt_Voyage.Text.Trim();
            }

            rp.xr_dtm_Cargo_C_TM.Text = dtm_Pickup_TM.Text.Trim() + " " + txt_Pickup_Time.Text.Trim();
            rp.xr_POL_POD.Text = txt_POL_Name.Text.Trim() + " - " + txt_POD_Name.Text.Trim();
            rp.xr_Cust_Name.Text = txt_Cust_Name.Text.Trim();
            //rp.xr_G_WT.Text = txt_G_WT.Text.Trim();
            //rp.xr_VIN.Text = "";
            rp.xr_Remarks.Text = txt_CNTR_QTY.Text;

            // txt_CNTR_Seal_No에 값이 있는지 검사 [2016.06.07 박정호]
            /*if (txt_CNTR_Seal_No.Text.Trim() == "")
            {
                rp.xr_CNTR_Seal_No.Text = f_om_cntr_seal.get_CNTR_Seal(txt_B_REF_No.Text.Trim()); ;
            }
            else
            {
                rp.xr_CNTR_Seal_No.Text = txt_CNTR_Seal_No.Text.Trim();
            }*/

            //rp.xr_Worklist_1.Text = "";
            //rp.xr_Worklist_2.Text = "";

            rp.ShowPreview();
        }


        //2016-06-03 김도연 Booking_Code 
        private void pop_Cnee_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CNEE");
            grd_Help2_View.Columns[0].FieldName = "cust_id";
            grd_Help2_View.Columns[1].FieldName = "cust_kname";
            grd_Help2.DataSource = dt_1;

            lbl_Title2.Text = "[ CNEE CODE ]";
            txt_DESC2.Text = "";
            txt_DESC2.Focus();
        }

        private void pop_Cnee_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cnee.Text == "")
            {
                txt_Cnee_Name.Text = "";
                return;
            }

            if (pop_Cnee.Text != "SELSHIP" || pop_Cnee.Text != "SELCNEE")
                txt_Cnee_Name.Properties.ReadOnly = false;
            else
                txt_Cnee_Name.Properties.ReadOnly = true;


            //=====
            dt_1 = f_co_customer.get_Customer(pop_Cnee.Text.Trim().Replace("'", "`"));
            if (dt_1.Rows.Count > 0)
            {
                txt_Cnee_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                //pop_Clearance.Focus();
            }
            else
            {
                XtraMessageBox.Show("Consignee Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cnee.Text = "";
                txt_Cnee_Name.Text = "";
                //pop_Truck.Focus();
            }

            txt_Preview_Eng_Name.Text = "";
            txt_Preview_Business_No.Text = "";
            mem_Preview_Addr1.Text = "";
            mem_Preview_E_Addr1.Text = "";

            //txt_Preview_Addr1.Text = "";
            //txt_Preview_Addr2.Text = "";
            //txt_Preview_Addr3.Text = "";
            //txt_Preview_Addr4.Text = "";
            //txt_Preview_Addr5.Text = "";
            //txt_Preview_E_Addr1.Text = "";
            //txt_Preview_E_Addr2.Text = "";
            //txt_Preview_E_Addr3.Text = "";
            //txt_Preview_E_Addr4.Text = "";
            //txt_Preview_E_Addr5.Text = "";

            dt_1.Dispose();
        }

        private void pop_Cnee_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cnee.Properties.PopupControl = pop_Help1;
        }

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            make_Print_PCL_BN_DOS();
        }

        private void cbo_Ship_Type_TextChanged(object sender, EventArgs e)
        {

        }

        private void frmBookingInput_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1267, 757);
        }

        private void dtm_DOCU_C_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_DOCU_C_TM.Text != "")
            {
                if (dtm_DOCU_C_TM.Text.Substring(0, 1) == "0" || dtm_DOCU_C_TM.Text.Substring(0, 1) == "_") dtm_DOCU_C_TM.EditValue = null;
            }
        }

        private void dtm_Cargo_C_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Cargo_C_TM.Text != "")
            {
                if (dtm_Cargo_C_TM.Text.Substring(0, 1) == "0" || dtm_Cargo_C_TM.Text.Substring(0, 1) == "_") dtm_Cargo_C_TM.EditValue = null;
            }
        }

        private void dtm_Pickup_TM_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Pickup_TM.Text != "")
            {
                if (dtm_Pickup_TM.Text.Substring(0, 1) == "0" || dtm_Pickup_TM.Text.Substring(0, 1) == "_") dtm_Pickup_TM.EditValue = null; 
            }
        }

        private void dtm_Port_1_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_1_ETD.Text != "")
            {
                if (dtm_Port_1_ETD.Text.Substring(0, 1) == "0" || dtm_Port_1_ETD.Text.Substring(0, 1) == "_") dtm_Port_1_ETD.EditValue = null;
            }
        }

        private void dtm_Port_1_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_1_ETA.Text != "")
            {
                if (dtm_Port_1_ETA.Text.Substring(0, 1) == "0" || dtm_Port_1_ETA.Text.Substring(0, 1) == "_") dtm_Port_1_ETA.EditValue = null;
            }
        }

        private void dtm_Port_2_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_2_ETD.Text != "")
            {
                if (dtm_Port_2_ETD.Text.Substring(0, 1) == "0" || dtm_Port_2_ETD.Text.Substring(0, 1) == "_") dtm_Port_2_ETD.EditValue = null;
            }
        }

        private void dtm_Port_2_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_2_ETA.Text != "")
            {
                if (dtm_Port_2_ETA.Text.Substring(0, 1) == "0" || dtm_Port_2_ETA.Text.Substring(0, 1) == "_") dtm_Port_2_ETA.EditValue = null;
            }
        }

        private void dtm_Port_3_ETD_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_3_ETD.Text != "")
            {
                if (dtm_Port_3_ETD.Text.Substring(0, 1) == "0" || dtm_Port_3_ETD.Text.Substring(0, 1) == "_") dtm_Port_3_ETD.EditValue = null;
            }
        }

        private void dtm_Port_3_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Port_3_ETA.Text != "")
            {
                if (dtm_Port_3_ETA.Text.Substring(0, 1) == "0" || dtm_Port_3_ETA.Text.Substring(0, 1) == "_") dtm_Port_3_ETA.EditValue = null;
            }
        }

        private void rad_LCL_CheckedChanged(object sender, EventArgs e)
        {

            // 2016 - 06 - 28 DG
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                if (rad_LCL.Checked == true)
                {
                    chk_DG_Cargo.Checked = false;
                    chk_DG_Cargo.Visible = false;
                }
                else
                {
                    chk_DG_Cargo.Checked = false;
                    chk_DG_Cargo.Visible = true;
                }
            }
            else
            {
                chk_DG_Cargo.Checked = false;
                chk_DG_Cargo.Visible = true;
            }
            
        }

        private void cmd_SOP_Click(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1;

            if (txt_Sales_No.Text != "")
            {
                dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    //=====
                    frmSales_Input_SOP _frm = new frmSales_Input_SOP();
                    _frm.txt_Sales_No.Text = txt_Sales_No.Text.Trim();
                    _frm.search_Sales_SOP(txt_Sales_No.Text.Trim());
                    _frm.cmd_Save.Enabled = false;
                    _frm.cmd_Delete.Enabled = false;
                    _frm.StartPosition = FormStartPosition.CenterScreen;
                    _frm.Show();
                }
            }
        }

        private void pop_Final_D_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Final_D.Properties.PopupControl = pop_Help1;
        }

        private void pop_Final_D_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FINAL DESTINATION CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ FINAL DESTINATION CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_Final_D_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Final_D.Text == "")
            {
                txt_Final_D_Name.Text = "";
                //dtm_Port_3_ETD.Focus();
                return;
            }

            if (cbo_Ship_Method.Text == "OCEAN")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_Final_D.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Final_D_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //dtm_Port_3_ETD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Final_D.Text = "";
                    txt_Final_D_Name.Text = "";
                    //pop_Port_3_To.Focus();
                }

                dt_1.Dispose();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_Final_D.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Final_D_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //txt_Port_1_FLTNo.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Final_D.Text = "";
                    txt_Final_D_Name.Text = "";
                    //pop_Port_3_To.Focus();
                }

                dt_1.Dispose();
            }
        }

        private void cmd_Get_SOP_Data_Click(object sender, EventArgs e)
        {
            SqlDataReader dr_1;
            SqlDataReader dr_2;
            DataTable dt_1 = new DataTable() ;
            string sUser_Depart = "";
            string sBuying, sSelling;
            int iRowHandle;

            if (txt_Sales_No.Text != "")
            {
                dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    dr_1.Read();
                
                    if (dr_1["w_id"].ToString().Trim() != "")
                    {
                        dt_1 = f_co_user.Get_USER(dr_1["w_id"].ToString().Trim());
                    }
                    
                    if (dt_1.Rows.Count > 0)
                    {
                        sUser_Depart = dt_1.Rows[0]["dept_id"].ToString().Trim();
                    }

                    // cust_id, cust_name, cnee, m_cnee, incoterms, n_o_rate 처리 필요 [2016.07.12 박정호]
                    pop_Cust_ID.Text = dr_1["k_company_code"].ToString().Trim();
                    txt_Cust_Name.Text = dr_1["k_company_name"].ToString().Trim();
                    pop_PIC_ID.Text = dr_1["k_company_pic_code"].ToString().Trim();
                    txt_PIC_Name.Text = dr_1["k_company_pic_name"].ToString().Trim();

                    //=====
                    if (pop_Cust_ID.Text == "TEMPSHIP")
                    {
                        txt_Cust_Name.Properties.ReadOnly = false;
                        txt_Cust_Name.Focus();

                        txt_PIC_Name.Properties.ReadOnly = false;
                        return;
                    }
                    else
                    {
                        txt_Cust_Name.Properties.ReadOnly = true;

                        txt_PIC_Name.Properties.ReadOnly = false;
                    }

                    switch (dr_1["ship_type"].ToString().Trim())
                    {
                        case "OE": cbo_Ship_Method.Text = "OCEAN"; cbo_Ship_Type.Text = "OUTBOUND"; break;
                        case "OI": cbo_Ship_Method.Text = "OCEAN"; cbo_Ship_Type.Text = "INBOUND"; break;
                        case "TT": cbo_Ship_Method.Text = "OCEAN"; cbo_Ship_Type.Text = "TRIANGLE"; break;
                        case "AE": cbo_Ship_Method.Text = "AIR"; cbo_Ship_Type.Text = "OUTBOUND"; break;
                        case "AI": cbo_Ship_Method.Text = "AIR"; cbo_Ship_Type.Text = "INBOUND"; break;
                        default: cbo_Ship_Method.Text = "OCEAN"; cbo_Ship_Type.Text = "INBOUND"; break;
                    }

                    switch(dr_1["mode"].ToString().Trim()){
                        case "FCL": rad_FCL.Checked = true; rad_LCL.Checked = false; break;
                        case "LCL": rad_FCL.Checked = false; rad_LCL.Checked = true; break;
                        default: rad_FCL.Checked = true; rad_LCL.Checked = false; break;
                    }

                    pop_Carr.Text = dr_1["liner_carr_coload_code"].ToString().Trim();
                    txt_Carr_Name.Text = dr_1["liner_carr_coload_name"].ToString().Trim();
                    pop_POL.Text = dr_1["pol_code"].ToString().Trim();
                    txt_POL_Name.Text = dr_1["pol_name"].ToString().Trim();
                    pop_POD.Text = dr_1["pod_code"].ToString().Trim();
                    txt_POD_Name.Text = dr_1["pod_name"].ToString().Trim();

                    
                    if (sUser_Depart != "" && sUser_Depart == "10")
                    {
                        if (dr_1["ship_type"].ToString().Trim() == "OE" || dr_1["ship_type"].ToString().Trim() == "AE")
                        {
                            pop_POD_Agent.Text = dr_1["cust_id"].ToString().Trim();
                            txt_Agent_POD_Name.Text = dr_1["cust_name"].ToString().Trim();
                        }
                        else if (dr_1["ship_type"].ToString().Trim() == "OI" || dr_1["ship_type"].ToString().Trim() == "AI")
                        {
                            pop_POL_Agent.Text = dr_1["cust_id"].ToString().Trim();
                            txt_Agent_POL_Name.Text = dr_1["cust_name"].ToString().Trim();
                        }
                    }
                    
                    pop_Port_1_From.Text = dr_1["pol_code"].ToString().Trim();
                    txt_Port_1_From_Name.Text = dr_1["pol_name"].ToString().Trim();
                    pop_Port_1_To.Text = dr_1["pod_code"].ToString().Trim();
                    txt_Port_1_To_Name.Text = dr_1["pod_name"].ToString().Trim();
                    txt_CNTR_QTY.Text = dr_1["vol"].ToString().Trim();
                    txt_G_WT.Text = dr_1["wt"].ToString().Trim();

                    mom_Remark.Text = dr_1["req1"].ToString().Trim() + "r\n" + dr_1["req2"].ToString().Trim();

                    //txt_Remark_1.Text = dr_1["req1"].ToString().Trim();
                    //txt_Remark_2.Text = dr_1["req2"].ToString().Trim();

                    tab_Booking.SelectedTabPage = tab_Main;
                }

                cbo_Ship_Method_TextChanged(null, null);                
                Application.DoEvents();
            }
        }

        private void txt_Sales_No_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                if (txt_Sales_No.Text != "")
                {
                    dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                    if (dr_1.HasRows)
                    {
                        cmd_Get_SOP_Data.Enabled = true;
                        cmd_SOP.Enabled = true;
                        lab_Caution.Visible = false;
                    }
                    else
                    {
                        cmd_Get_SOP_Data.Enabled = false;
                        cmd_SOP.Enabled = false;
                        lab_Caution.Visible = true;
                    }
                }
                else
                {
                    cmd_Get_SOP_Data.Enabled = false;
                    cmd_SOP.Enabled = false;
                    lab_Caution.Visible = false;
                }
            }
        }

        private void txt_Sales_No_Leave(object sender, EventArgs e)
        {
            if (txt_Sales_No.Text != "")
            {
                dr_1 = f_om_sales_sop.get_Sales_SOP(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    cmd_Get_SOP_Data.Enabled = true;
                    cmd_SOP.Enabled = true;
                    lab_Caution.Visible = false;
                }
                else
                {
                    cmd_Get_SOP_Data.Enabled = false;
                    cmd_SOP.Enabled = false;
                    lab_Caution.Visible = true;
                }
            }
            else
            {
                cmd_Get_SOP_Data.Enabled = false;
                cmd_SOP.Enabled = false;
                lab_Caution.Visible = false;
            }
        }

        private void cmd_HBL_No_List_Click(object sender, EventArgs e)
        {
            txt_HBL_No.Text = "";
            lst_HBL_No.Text = "";
            lst_HBL_No.Items.Clear();


            pnl_HBL_No_List.Location = new Point(515, 60);
            pnl_HBL_No_List.Visible = true;

            if (txt_B_REF_No.Text.Trim() != "")
            {
                dt_1 = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim());

                for (int i = 0; i < dt_1.Rows.Count; i++)
                {
                    lst_HBL_No.Items.Add(dt_1.Rows[i]["hbl_no"].ToString());
                }
            }
        }

        private void cmd_HBL_No_Insert_Click(object sender, EventArgs e)
        {
            int sFlag = 0;

            if (txt_HBL_No.Text.Trim() != "")
            {
                for (int j = 0; j < lst_HBL_No.ItemCount; j++)
                {
                    if (txt_HBL_No.Text.Trim() == lst_HBL_No.Items[j].ToString().Trim())
                    {
                        sFlag = 1;
                    }
                }

                if (sFlag == 0)
                {
                    lst_HBL_No.Items.Add(txt_HBL_No.Text.Trim());
                    txt_HBL_No.Text = "";
                }
            }
            else
            {
                txt_HBL_No.Text = "";
            }
        }

        private void cmd_HBL_No_Delete_Click(object sender, EventArgs e)
        {
            lst_HBL_No.Items.Remove(lst_HBL_No.SelectedItem);
        }

        private void cmd_HBL_No_Close_Click(object sender, EventArgs e)
        {
            pnl_HBL_No_List.Visible = false;
        }

        private void cmd_HBL_No_Save_Click(object sender, EventArgs e)
        {
            cbo_HBL_No.Text = "";
            cbo_HBL_No.Properties.Items.Clear();
            Boolean chkFirst = true;

            if (lst_HBL_No.Items.Count > 0)
            {
                for (int i = 0; i < lst_HBL_No.Items.Count; i++)
                {
                    if (lst_HBL_No.Items[i].ToString().Trim() != "")
                    {
                        cbo_HBL_No.Properties.Items.Add(lst_HBL_No.Items[i].ToString().Trim());

                        if (chkFirst == true)
                        {
                            cbo_HBL_No.Text = lst_HBL_No.Items[i].ToString();
                            chkFirst = false;
                        }
                    }
                }

                pnl_HBL_No_List.Visible = false;
            }
            else
            {
                //XtraMessageBox.Show("HBL No not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pnl_HBL_No_List.Visible = false;
            }
        }

        private void cmd_Truck_EDI_Click(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck.Text == "ABC008")
            {
                if (frmMain._frmTruck_Status == null) frmMain._frmTruck_Status = new frmTruck_Status();
                if (frmMain._frmTruck_Status.IsDisposed == true) frmMain._frmTruck_Status = new frmTruck_Status();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmMain._frmTruck_Status.GetType(), frmMain._Main_Frm))
                    {
                        //=====
                        frmMain._frmTruck_Status = new frmTruck_Status();
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "ABC로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    //=====
                    frmTruck_Status _frm = new frmTruck_Status();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();

                    if (txt_B_REF_No.Text.Trim() != "")
                    {
                        _frm.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                        _frm.cbo_Truck_Code.Text = "ABC로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frm.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.cbo_Truck_Code.Text = "ABC로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                }

            }
            else if (pop_Truck.Text == "WON189") //===== 원더로지스
            {
                if (frmMain._frmTruck_Status == null) frmMain._frmTruck_Status = new frmTruck_Status();
                if (frmMain._frmTruck_Status.IsDisposed == true) frmMain._frmTruck_Status = new frmTruck_Status();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmMain._frmTruck_Status.GetType(), frmMain._Main_Frm))
                    {
                        //=====
                        frmMain._frmTruck_Status = new frmTruck_Status();
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmMain._frmTruck_Status.MdiParent = this.MdiParent;
                        frmMain._frmTruck_Status.Show();

                        if (txt_B_REF_No.Text.Trim() != "")
                        {
                            frmMain._frmTruck_Status.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmMain._frmTruck_Status.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                            frmMain._frmTruck_Status.cbo_Truck_Code.Text = "원더로지스";
                            frmMain._frmTruck_Status.cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    //=====
                    frmTruck_Status _frm = new frmTruck_Status();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();

                    if (txt_B_REF_No.Text.Trim() != "")
                    {
                        _frm.txt_Booking_No.Text = txt_B_REF_No.Text.Trim();
                        _frm.cbo_Truck_Code.Text = "원더로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frm.dtm_Date1.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                        _frm.cbo_Truck_Code.Text = "원더로지스";
                        _frm.cmd_Search_Click(null, null);
                    }
                }

            }
            else
            {
                XtraMessageBox.Show("[ABC008] ABC Logis & [WON189] 원더로지스 업체 만 가능한 EDI 입니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }


        }

        private void cmd_Copy_Check_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            if (txt_B_REF_No.Text.Trim() == "")
            {
                //=====
                string sSet_No = null;
                string sResult = null;
                string sHBL_No_Text = null;
                string sCheck_Copy = "";

                //===== New Save
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to copy-save it...?   ", "[ Copy ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                // COPY시, 삭제할 항목 체크
                /*---------------------------------------------------------------------------------
                   1. MBL / HBL No           2. Customer PIC             3. Close Time
                   4. Up Place               5. Down Place               6. Trucker
                   7. Clearance              8. Insurance                9. POL / POD
                  10. Vessel / Voyage       11. Carrier / Liner         12. Co-Load
                  13. POL / POD Agent       14. PKG QTY                 15. Dimension
                  16. Gross W/T             17. Charge W/T              18. ETD / ETA
                  19. Container QTY         20. Container / Seal No     21. Booking No
                  22. FORMAN PIC            23. Freight Charge          24. Customs
                  25. Truck                 26. Insurance               27. Document
                  28. Packing               29. CFS                     30. Booking Mail
                  31. Pre-Alert Mail        32. Arrival Notics Mail     33. Delivery Order Mail
                  34. SSR Mail 
                -----------------------------------------------------------------------------------*/

                // 1. MBL / HBL No
                if (chk_COPY_MBL_HBL.Checked == true)
                {
                    sCheck_Copy += "Y";
                    //txt_MBL_No.Text = "";
                    cbo_MBL_No.Text = "";
                    cbo_MBL_No.Properties.Items.Clear();
                    cbo_HBL_No.Text = "";
                    cbo_HBL_No.Properties.Items.Clear();
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 2. Customser PIC
                if (chk_COPY_Customer.Checked == true)
                {
                    sCheck_Copy += "Y";
                    
                    pop_PIC_ID.Text = "";
                    txt_PIC_Name.Text = "";
                    txt_Cust_TEL.Text = "";
                    txt_Cust_FAX.Text = "";
                    txt_Cust_EMail.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 3. Close Time
                if (chk_COPY_Close_Time.Checked == true)
                {
                    sCheck_Copy += "Y";

                    dtm_Cargo_C_TM.Text = "";
                    txt_Cargo_Close_Time.Text = "";

                    dtm_DOCU_C_TM.Text = "";
                    txt_Doc_Close_Time.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }


                // 4. Up Place
                if (chk_COPY_Up_Place.Checked == true)
                {
                    sCheck_Copy += "Y";

                    dtm_Pickup_TM.Text = "";
                    txt_Pickup_Time.Text = "";

                    pop_UP.Text = "";
                    txt_Up_Name.Text = "";
                    txt_Place_PIC.Text = "";
                    txt_Place_Seq.Text = "";
                    txt_Place_TEL.Text = "";
                    txt_Place_Addr.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }


                // 5. Down Place
                if (chk_COPY_Down_Place.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Down.Text = "";
                    txt_Down_Name.Text = "";
                    txt_Bring_Seq.Text = "";
                    txt_Bring_PIC.Text = "";
                    txt_Bring_TEL.Text = "";
                    txt_Bring_Addr.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 6. Trucker
                if (chk_COPY_Trucker.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Truck.Text = "";
                    txt_Truck_Name.Text = "";
                    pop_Truck_PIC_ID.Text = "";
                    txt_Truck_PIC_Name.Text = "";
                    txt_Truck_PIC_Email.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 7. Clearance
                if (chk_COPY_Clearance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Clearance.Text = "";
                    txt_Clearance_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 8. Insurance
                if (chk_COPY_Insurance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Insurance.Text = "";
                    txt_Insurance_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 9. POL / POD
                if (chk_COPY_POL_POD.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_POL.Text = "";
                    txt_POL_Name.Text = "";

                    pop_POD.Text = "";
                    txt_POD_Name.Text = "";

                    pop_Port_1_From.Text = "";
                    txt_Port_1_From_Name.Text = "";

                    pop_Port_1_To.Text = "";
                    txt_Port_1_To_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 10. Vessel / Voyage
                //     Document Closing Time
                //     Cargo Closing Time
                //     ETD
                //     ETA

                if (chk_COPY_Vessel_Voyage.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Vessel.Text = "";
                    txt_Voyage.Text = "";

                    dtm_DOCU_C_TM.Text = "";
                    dtm_DOCU_C_TM.EditValue = null;

                    dtm_Cargo_C_TM.Text = "";
                    dtm_Cargo_C_TM.EditValue = null;

                    dtm_Port_1_ETD.Text = "";
                    dtm_Port_1_ETD.EditValue = null;

                    dtm_Port_2_ETD.Text = "";
                    dtm_Port_2_ETD.EditValue = null;

                    dtm_Port_3_ETD.Text = "";
                    dtm_Port_3_ETD.EditValue = null;

                    dtm_Port_1_ETA.Text = "";
                    dtm_Port_1_ETA.EditValue = null;

                    dtm_Port_2_ETA.Text = "";
                    dtm_Port_2_ETA.EditValue = null;

                    dtm_Port_3_ETA.Text = "";
                    dtm_Port_3_ETA.EditValue = null;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 11. Carrier / Liner
                if (chk_COPY_Carrier_Liner.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_Carr.Text = "";
                    txt_Carr_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 12. Co-Load
                if (chk_COPY_Co_Load.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_CoLoad.Text = "";
                    txt_CoLoad_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 13. POL / POD Agent
                if (chk_COPY_POL_POD_Agent.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_POL_Agent.Text = "";
                    txt_Agent_POL_Name.Text = "";

                    pop_POD_Agent.Text = "";
                    txt_Agent_POD_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 14. PKG QTY
                if (chk_COPY_PKG_QTY.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_PKG_QTY.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 15. Dimension
                if (chk_COPY_Dimension.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Dimension.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 16. Gross W/T
                if (chk_COPY_Gross_WT.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_G_WT.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 17. Charge W/T
                if (chk_COPY_Charge_WT.Checked == true)
                {
                    sCheck_Copy += "Y";                 
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 18. ETD / ETA
                if (chk_COPY_ETD_ETA.Checked == true)
                {
                    sCheck_Copy += "Y";

                    dtm_Port_1_ETD.Text = "";
                    txt_Port_1_ETD_Time.Text = "";
                    dtm_Port_1_ETA.Text = "";
                    txt_Port_1_ETD_Time.Text = "";
                    txt_Port_1_FLTNo.Text = "";

                    dtm_Port_2_ETD.Text = "";
                    txt_Port_2_ETD_Time.Text = "";
                    dtm_Port_2_ETA.Text = "";
                    txt_Port_2_ETD_Time.Text = "";
                    txt_Port_2_FLTNo.Text = "";

                    dtm_Port_3_ETD.Text = "";
                    txt_Port_3_ETD_Time.Text = "";
                    dtm_Port_3_ETA.Text = "";
                    txt_Port_3_ETD_Time.Text = "";
                    txt_Port_3_FLTNo.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 19. Container QTY
                if (chk_COPY_Container_QTY.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_CNTR_QTY.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 20. Container / Seal No
                if (chk_COPY_Container_Seal_No.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_CNTR_Seal_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 21. Booking No
                if (chk_COPY_Booking_No.Checked == true)
                {
                    sCheck_Copy += "Y";

                    txt_Booking_No.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 22. FORMAN PIC
                if (chk_COPY_FM.Checked == true)
                {
                    sCheck_Copy += "Y";

                    pop_FM_Sales.Text = "";
                    txt_FM_Sales_Name.Text = "";

                    pop_FM_OP.Text = "";
                    txt_FM_OP_Name.Text = "";

                    pop_FM_CS.Text = "";
                    txt_FM_CS_Name.Text = "";
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 23. Freight Charge
                if (chk_COPY_FRT_Charge.Checked == true)
                {
                    sCheck_Copy += "Y";                    
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 24. Customs
                if (chk_COPY_JOB_Customs.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Customs.Checked = false;
                    txt_Customs.Text = "";
                    cmd_Customs.Text = "Action";
                    cmd_Customs.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 25. Truck
                if (chk_COPY_JOB_Truck.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Truck_Arrangement.Checked = false;
                    txt_Truck_Arrangement.Text = "";
                    cmd_Truck_Arrangement.Text = "Action";
                    cmd_Truck_Arrangement.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 26. Insurance
                if (chk_COPY_JOB_Insurance.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Insu.Checked = false;
                    txt_Insu.Text = "";
                    cmd_Insu.Text = "Action";
                    cmd_Insu.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 27. Document
                if (chk_COPY_JOB_Document.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Doc.Checked = false;
                    cmd_Doc.Text = "Action";
                    cmd_Doc.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 28. Packing
                if (chk_COPY_JOB_Packing.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Packing.Checked = false;
                    txt_Packing.Text = "";
                    cmd_Packing.Text = "Action";
                    cmd_Packing.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 29. CFS
                if (chk_COPY_JOB_CFS.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_CFS.Checked = false;
                    txt_CFS.Text = "";
                    cmd_CFS.Text = "Action";
                    cmd_CFS.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 30. Booking Mail
                if (chk_COPY_JOB_Mail_0.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_0.Checked = false;
                    txt_Mail_0.Text = "";
                    cmd_Mail_0.Text = "Action";
                    cmd_Mail_0.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 31. Pre-Alert Mail
                if (chk_COPY_JOB_Mail_1.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_1.Checked = false;
                    txt_Mail_1.Text = "";
                    cmd_Mail_1.Text = "Action";
                    cmd_Mail_1.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 32. Arrival Notics Mail
                if (chk_COPY_JOB_Mail_2.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_2.Checked = false;
                    txt_Mail_2.Text = "";
                    cmd_Mail_2.Text = "Action";
                    cmd_Mail_2.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 33. Delivery Order Mail
                if (chk_COPY_JOB_Mail_3.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_3.Checked = false;
                    txt_Mail_3.Text = "";
                    cmd_Mail_3.Text = "Action";
                    cmd_Mail_3.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                // 34. SSR Mail
                if (chk_COPY_JOB_Mail_4.Checked == true)
                {
                    sCheck_Copy += "Y";

                    chk_Mail_4.Checked = false;
                    txt_Mail_4.Text = "";
                    cmd_Mail_4.Text = "Action";
                    cmd_Mail_4.Image = OMS.Properties.Resources.red_ball;
                }
                else
                {
                    sCheck_Copy += "N";
                }

                //-------------------------------------------------------------------------------------

                //===== 새로운 Booking No 채번
                sSet_No = f_co_set_no.getSetNo("BOOKING");
                Application.DoEvents();

                //===== Save HBL No Table
                for (int i = 0; i < cbo_HBL_No.Properties.Items.Count; i++)
                {
                    sResult = f_om_booking.save_HBL_No(sSet_No, (i + 1).ToString("00"), cbo_HBL_No.Properties.Items[i].ToString());

                    if (i == 0)
                    {
                        sHBL_No_Text = cbo_HBL_No.Properties.Items[i].ToString();
                    }
                    else
                    {
                        sHBL_No_Text = sHBL_No_Text + ", " + cbo_HBL_No.Properties.Items[i].ToString();
                    }
                }
                Application.DoEvents();

                //===== Copy Booking Main Table
                sResult = f_om_booking.copy_Booking_SI(this, sSet_No, sHBL_No_Text, Common.comVarUserID, "N");
                Application.DoEvents();

                //===== Copy Booking Check 
                bool bChk_Cust_ID = f_om_booking_copy_check.exist_Booking_Copy_Check(pop_Cust_ID.Text.Trim());
                if (bChk_Cust_ID == true)
                    sResult = f_om_booking_copy_check.update_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), sCheck_Copy.Trim());
                else
                    sResult = f_om_booking_copy_check.save_Booking_Copy_Check(pop_Cust_ID.Text.Trim(), sCheck_Copy.Trim());
                
                Application.DoEvents();
               
                //===== Job Process Check Save
                sResult = f_om_job_check.delete_Job_Check(sSet_No, pop_Cust_ID.Text.Trim());
                save_Job_Process_Check(sSet_No, pop_Cust_ID.Text.Trim());
                Application.DoEvents();

                //===== 업무팀에 Notics 통보
                //if (pop_FM_OP.Text.Trim() != "")
                //    sResult = f_om_notics.save_Notics("BOOKING", sSet_No, Common.comVarUserID, pop_FM_OP.Text.Trim());

                //=====
                txt_B_REF_No.Text = sSet_No;
                cmd_Search_Click(null, null);

                //===== 비즈톡 전송
                //cmd_Biz_Send_Click(null, null);

                //=====
                XtraMessageBox.Show("Copy-Save Completed...!   ", "[ Copy ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txt_B_REF_No.Focus();
                pnl_Copy.Visible = false;

            }
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close_Copy_Check_Click(object sender, EventArgs e)
        {
            pnl_Copy.Visible = false;
        }

        private void pnl_Copy_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                pnl_Copy.Left += e.X - PanelMouseDownLocation.X;
                pnl_Copy.Top += e.Y - PanelMouseDownLocation.Y;
            }

        }

        private void pnl_Copy_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void cbo_CargoType_TextChanged(object sender, EventArgs e)
        {
            if (cbo_Ship_Method.Text == "AIR")
                return;

            if (cbo_CargoType.Text.StartsWith("CY") == true || cbo_CargoType.Text.EndsWith("CY") == true)
                rad_FCL.Checked = true;
            else
                rad_LCL.Checked = true;
        }    

        private void tg_JOB_ON_OFF_Toggled(object sender, EventArgs e)
        {
            if (tg_JOB_ON_OFF.IsOn)
            {
                chk_Customs.Checked = false;
                chk_Truck_Arrangement.Checked = false;
                chk_Insu.Checked = false;
                chk_Doc.Checked = false;
                chk_Packing.Checked = false;
                chk_CFS.Checked = false;
                chk_Mail_0.Checked = false;
                chk_Mail_1.Checked = false;
                chk_Mail_2.Checked = false;
                chk_Mail_3.Checked = false;
                chk_Mail_4.Checked = false;
            }
            else
            {
                chk_Customs.Checked = true;
                chk_Truck_Arrangement.Checked = true;
                chk_Insu.Checked = true;
                chk_Doc.Checked = true;
                chk_Packing.Checked = true;
                chk_CFS.Checked = true;
                chk_Mail_0.Checked = true;
                chk_Mail_1.Checked = true;
                chk_Mail_2.Checked = true;
                chk_Mail_3.Checked = true;
                chk_Mail_4.Checked = true;
            }
        }

        private void tab_Process_Paint(object sender, PaintEventArgs e)
        {

        }

        private void tab_Booking_Click(object sender, EventArgs e)
        {

        }

        private void cmd_Close2_Click(object sender, EventArgs e)
        {
            ////=====
            pop_Cust_ID.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();

            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_POD_Agent.ClosePopup();
            pop_POL_Agent.ClosePopup();
            
            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_FM_OP.ClosePopup();
            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();

            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();

            pop_Port_1_From.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_3_From.ClosePopup();

            pop_Port_1_To.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_To.ClosePopup();


            pop_Final_D.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void grd_Help2_Click(object sender, EventArgs e)
        {
            int iRowHandle = grd_Help2_View.FocusedRowHandle;
            string sCust_ID = "";
            DataTable dt_Preview = new DataTable();

            sCust_ID = grd_Help2_View.GetRowCellValue(iRowHandle, "cust_id").ToString();
            dt_Preview = f_co_customer.get_Customer(sCust_ID);

            if (dt_Preview.Rows.Count > 0)
            {
                txt_Preview_Eng_Name.Text = dt_Preview.Rows[0]["cust_ename"].ToString().Trim();
                txt_Preview_Business_No.Text = dt_Preview.Rows[0]["business_no"].ToString().Trim();
                mem_Preview_Addr1.Text = dt_Preview.Rows[0]["n_addr"].ToString().Trim();
                mem_Preview_E_Addr1.Text = dt_Preview.Rows[0]["ne_addr"].ToString().Trim();

                //txt_Preview_Addr1.Text = dt_Preview.Rows[0]["addr_1"].ToString().Trim();
                //txt_Preview_Addr2.Text = dt_Preview.Rows[0]["addr_2"].ToString().Trim();
                //txt_Preview_Addr3.Text = dt_Preview.Rows[0]["addr_3"].ToString().Trim();
                //txt_Preview_Addr4.Text = dt_Preview.Rows[0]["addr_4"].ToString().Trim();
                //txt_Preview_Addr5.Text = dt_Preview.Rows[0]["addr_5"].ToString().Trim();
                //txt_Preview_E_Addr1.Text = dt_Preview.Rows[0]["e_addr_1"].ToString().Trim();
                //txt_Preview_E_Addr2.Text = dt_Preview.Rows[0]["e_addr_2"].ToString().Trim();
                //txt_Preview_E_Addr3.Text = dt_Preview.Rows[0]["e_addr_3"].ToString().Trim();
                //txt_Preview_E_Addr4.Text = dt_Preview.Rows[0]["e_addr_4"].ToString().Trim();
                //txt_Preview_E_Addr5.Text = dt_Preview.Rows[0]["e_addr_5"].ToString().Trim();
            }
            dt_Preview.Dispose();
        }

        private void grd_Help2_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help2_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help2_View.GetRowCellValue(rowHandle, col_CODE2).ToString().Trim();

            //=====
            switch (lbl_Title2.Text.Trim())
            {
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ DELIVERY SEA PORT CODE ]": { pop_Dli_Port_Code.Text = sCode; break; }
                case "[ CARRIER/LINER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ CO-LOAD CODE ]": { pop_CoLoad.Text = sCode; break; }
                case "[ POD AGENT CODE ]": { pop_POD_Agent.Text = sCode; break; }
                case "[ POL AGENT CODE ]": { pop_POL_Agent.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ OP PIC USER CODE ]": { pop_FM_OP.Text = sCode; break; }
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
                case "[ SHED UP CODE ]": { pop_UP.Text = sCode; break; }
                case "[ SHED DOWN CODE ]": { pop_Down.Text = sCode; break; }
                case "[ TRUCKER CODE ]": { pop_Truck.Text = sCode; break; }
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                case "[ CLEARANCE CODE ]": { pop_Clearance.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_PIC_ID.Text = sCode; break; }

                case "[ CNEE CODE ]": { pop_Cnee.Text = sCode; break; }
               // case "[ CUSTOMS OFFICE ]": { pop_Customs_Office.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close2_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DELIVERY SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ SHIPPER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CUSTOMER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CONSIGNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ UP PLACE CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ DEPARTURE PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ARRIVAL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CARRIER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CONSOL CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ DOWN PLACE CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SHED DOWN CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "FIVE"); break; }
                    case "[ SHED UP CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 1 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 2 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FROM AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TO AIR PORT 3 CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ FINAL DESTINATION CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void txt_DESC2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title2.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CARRIER/LINER CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ CO-LOAD CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ POL AGENT CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View2("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC2.Text.Trim(), "FOUR"); break; }
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help2_View.Focus();
            }
        }


        private void search_Code_Grid_View2(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
                                          string sArg_Key, string sArg_Flag)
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
                        grd_Help2.DataSource = dt_Imsi;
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
                        grd_Help2.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");


                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
                        grd_Help2.DataSource = dt_Imsi;
                    }
                    break;
            }


        }

        private void grd_Help2_KeyDown(object sender, KeyEventArgs e)
        {
             //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help2_DoubleClick(null, null);
        }

        private void grd_Help2_View_KeyUp(object sender, KeyEventArgs e)
        {
             if (e.KeyCode == Keys.Up || e.KeyCode == Keys.Down)
            {
                int iRowHandle = grd_Help2_View.FocusedRowHandle;
                string sCust_ID = "";
                DataTable dt_Preview = new DataTable();

                sCust_ID = grd_Help2_View.GetRowCellValue(iRowHandle, "cust_id").ToString();
                dt_Preview = f_co_customer.get_Customer(sCust_ID);

                if (dt_Preview.Rows.Count > 0)
                {
                    txt_Preview_Eng_Name.Text = dt_Preview.Rows[0]["cust_ename"].ToString().Trim();
                    txt_Preview_Business_No.Text = dt_Preview.Rows[0]["business_no"].ToString().Trim();
                    mem_Preview_Addr1.Text = dt_Preview.Rows[0]["n_addr"].ToString().Trim();
                    mem_Preview_E_Addr1.Text = dt_Preview.Rows[0]["ne_addr"].ToString().Trim();

                    //txt_Preview_Addr1.Text = dt_Preview.Rows[0]["addr_1"].ToString().Trim();
                    //txt_Preview_Addr2.Text = dt_Preview.Rows[0]["addr_2"].ToString().Trim();
                    //txt_Preview_Addr3.Text = dt_Preview.Rows[0]["addr_3"].ToString().Trim();
                    //txt_Preview_Addr4.Text = dt_Preview.Rows[0]["addr_4"].ToString().Trim();
                    //txt_Preview_Addr5.Text = dt_Preview.Rows[0]["addr_5"].ToString().Trim();
                    //txt_Preview_E_Addr1.Text = dt_Preview.Rows[0]["e_addr_1"].ToString().Trim();
                    //txt_Preview_E_Addr2.Text = dt_Preview.Rows[0]["e_addr_2"].ToString().Trim();
                    //txt_Preview_E_Addr3.Text = dt_Preview.Rows[0]["e_addr_3"].ToString().Trim();
                    //txt_Preview_E_Addr4.Text = dt_Preview.Rows[0]["e_addr_4"].ToString().Trim();
                    //txt_Preview_E_Addr5.Text = dt_Preview.Rows[0]["e_addr_5"].ToString().Trim();
                }
                dt_Preview.Dispose();
            }
        }

        private void cbo_MBL_No_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txt_B_REF_No.Text.Trim() != "")
            {
                cbo_HBL_No.Text = "";
                cbo_HBL_No.Properties.Items.Clear();

                SqlDataReader dr_house_list = null;

                dr_house_list = f_om_booking.get_House_Detail(txt_B_REF_No.Text.Trim(), cbo_MBL_No.Text.Trim(), "S");
                if (dr_house_list.HasRows)
                {
                    while (dr_house_list.Read())
                    {
                        if (cbo_HBL_No.Text == "") cbo_HBL_No.Text = dr_house_list["HBL_NO"].ToString().Trim();
                        cbo_HBL_No.Properties.Items.Add(dr_house_list["HBL_NO"].ToString().Trim());
                    }
                }
                dr_house_list.Close();
            }
        }

        private void cmd_Biz_Send_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCust_Name, sSales_Man_Name = "", sURL, sMobile_No = "", sBiz_Talk = "", sBooking_No = "", sPosition_ID = "", sPosition_Name = "", sContens = "";
            string sShip_Method = "", sShip_Type = "", sPOL = "", sETD = "", sPOD = "", sETA = "", sG_WT = "", sCNTR_Qty = "", sFCL_LCL = "";
            string sCS_PIC = "", sCS_Position_ID = "", sCS_Position_Name = "";
            string sHHK_Name = "황해경", sHHK_Mobile = "01057375991";   //== 예외처리

            //=====
            if (txt_B_REF_No.Text.Trim() == "" || txt_Cust_Name.Text.Trim() == "" || pop_FM_Sales.Text.Trim() == "")
                return;

            //=====
            SqlDataReader dr_1;

            //=====
            sBooking_No = txt_B_REF_No.Text.Trim();
            sCust_Name = txt_Cust_Name.Text.Trim();

            //===== 이미 전송 Check
            dr_1 = f_web_biz_send.get_Web_Biz_Send(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                return;
            }
            dr_1.Close();

            //=====
            dr_1 = f_co_user.get_USER(pop_FM_Sales.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                sBiz_Talk = dr_1["BIZ_TALK"].ToString().Trim().Replace("-", "");
                sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
            }
            dr_1.Close();

            //=====
            dr_1 = f_om_booking.get_Booking_1(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                sShip_Method = dr_1["SHIP_METHOD"].ToString().Trim().Replace("-", "");
                switch (sShip_Method)
                {
                    case "S": { sShip_Method = "SEA"; break; }
                    case "A": { sShip_Method = "AIR"; break; }
                    default: { sShip_Method = ""; break; }
                }

                sShip_Type = dr_1["SHIP_TYPE"].ToString().Trim().Replace("-", "");
                switch (sShip_Type)
                {
                    case "O": { sShip_Type = "Outbound"; break; }
                    case "I": { sShip_Type = "Inbound"; break; }
                    default: { sShip_Type = ""; break; }
                }

                sPOL = dr_1["POL_NAME"].ToString().Trim().Replace("-", "");
                sPOD = dr_1["POD_NAME"].ToString().Trim().Replace("-", "");

                sETD = dr_1["PORT_1_ETD"].ToString().Trim().Replace("-", "");
                if (sETD != "") sETD = Common.convert_8_DateTime(sETD);

                sETA = dr_1["PORT_1_ETA"].ToString().Trim().Replace("-", "");
                if (sETA != "") sETA = Common.convert_8_DateTime(sETA);

                sG_WT = dr_1["G_WT"].ToString().Trim();
                if (sG_WT != "") sG_WT = Common.convert_Number_Format(sG_WT);

                sCNTR_Qty = dr_1["CNTR_QTY"].ToString().Trim();
                sFCL_LCL = dr_1["FCL_LCL"].ToString().Trim();
            }
            dr_1.Close();

            //== 실제
            sURL = "F*MOLS 바로가기^WL^" +
                   "http://61.33.194.130:8900/";

            ////== Test
            //sURL = "F*MOLS Web^WL^" +
            //       "http://61.33.194.130:8900/" + sURL_Customer + "/QuickView_param.html?formname=Work\\form_SeaInformation.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "^" +
            //       "http://61.33.194.130:8900/" + sURL_Customer + "/QuickView_param.html?formname=Work\\form_SeaInformation.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "|" +
            //       "F*MOLS Mobile^AL^" +
            //       "http://61.33.194.130:8910//mfmols/QuickView_param.html?formname=Frame\\frmKakao.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I" +
            //       "^" +
            //       "http://61.33.194.130:8910//mfmols/QuickView_param.html?formname=Frame\\frmKakao.xfdl&gv_Cust_Code=" + pop_CNEE_Code.Text.Trim() +
            //       "&gv_Cust_Name=" + txt_Cust_Name.Text.Trim() + "&gv_Search_Data=" + txt_HBL_No.Text.Trim() + "&gv_Bound=I";

            //=====
            if (sMobile_No != "" && sBiz_Talk == "Y")
            {
                if (sShip_Method == "SEA")
                {

                    //===== 포맨 영업사원에게 발송하는 부분 (부킹 등록 내용으로 변경)
                    //===== 로그인 정보 가져오기
                    dr_1 = f_co_user.get_USER(Common.comVarUserID);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();                       
                        sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                        sPosition_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                    }
                    dr_1.Close();

                    dr_1 = f_co_position.get_Position_1(sPosition_ID);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        sPosition_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                    }
                    dr_1.Close();

                    sContens = "안녕하세요. \n";
                    sContens = sContens + "포맨해운항공(주) / " + sSales_Man_Name + " " + sPosition_Name + "입니다.\n";
                    sContens = sContens + "귀사의 부킹을 하기와 같이 접수하였으니 참고 바랍니다.\n";
                    sContens = sContens + "문의 사항은 담당자에게 유선 및 이메일로 전달해주세요.\n\n";
                    sContens = sContens + " ▶ OMS NO : " + sBooking_No + "\n";
                    if (txt_Shipper_Name.Text.Trim() != "") //===== 서민성 과장 요청으로 추가 [2020-04-28]
                        sContens = sContens + " ▶ SHIPPER : " + txt_Shipper_Name.Text.Trim() + " \n";
                    sContens = sContens + " ▶ CONSIGNEE : " + txt_Cust_Name.Text.Trim() + " \n";
                    sContens = sContens + " ▶ VESSEL : " + txt_Vessel.Text.Trim() + " \n";
                    sContens = sContens + " ▶ VOYAGE : " + txt_Voyage.Text.Trim() + " \n";
                    sContens = sContens + " ▶ POL : " + txt_POL_Name.Text.Trim() + " \n";
                    sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                    sContens = sContens + " ▶ POD : " + txt_POD_Name.Text.Trim() + " \n";
                    sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";
                    sContens = sContens + " ▶ CARGO TYPE\n";

                    if (cbo_Fcl_Lcl.Text.Trim() == "LCL")
                    {
                        sContens = sContens + "   - CONTAINER TYPE : LCL \n";
                        if (txt_PKG_QTY.Text.Trim() != "")
                            sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                        if (txt_G_WT.Text.Trim() != "")
                            sContens = sContens + "   - WEIGHT : " + txt_G_WT.Text.Trim() + " KGS \n";
                        if (txt_Dimension.Text.Trim() != "")
                            sContens = sContens + "   - CBM : " + txt_Dimension.Text.Trim() + " \n";
                    }
                    else if (cbo_Fcl_Lcl.Text.Trim() == "FCL")
                    {
                        sContens = sContens + "   - CONTAINER TYPE : FCL \n";
                        if (txt_CNTR_QTY.Text.Trim() != "" && rad_FCL.Checked == true)
                            sContens = sContens + "   - SIZE : " + txt_CNTR_QTY.Text.Trim() + " \n";
                        //===== 서민성 과장 요청으로 추가 [2020-04-28]
                        if (txt_PKG_QTY.Text.Trim() != "")
                            sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                    }
                    
                    sCS_PIC = "";
                    sCS_Position_ID = "";
                    sCS_Position_Name = "";
                    //===== 로그인 정보 가져오기
                    dr_1 = f_co_user.get_USER(pop_FM_CS.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        sCS_PIC = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                        sCS_Position_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                    }
                    dr_1.Close();

                    dr_1 = f_co_position.get_Position_1(sCS_Position_ID);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        sCS_Position_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                    }
                    dr_1.Close();

                    sContens = sContens + " ▶ CS PIC : " + sCS_PIC + " " + sCS_Position_Name;
                                        
                    //sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out(sSales_Man_Name, sBooking_No, sCust_Name, sMobile_No, sURL, sShip_Method, sShip_Type, sPOL, sETD, sPOD, sETA, sFCL_LCL, sCNTR_Qty);

                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No, sContens, "82");
                    Application.DoEvents();

                    sResult = f_web_biz_send.save_Web_Biz_Send(sBooking_No, "등록");

                    //===== 예외사항 DAE140 (디와이엠솔루션)  TAI001 (대한방직) GWA003 (광동제약) 일 경우 황해경이사 에게 전송
                    if ((pop_Cust_ID.Text.Trim() == "DAE140" || pop_Cust_ID.Text.Trim() == "TAI001" || pop_Cust_ID.Text.Trim() == "GWA003") && sSales_Man_Name != sHHK_Name)
                    {
                        //sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out(sHHK_Name, sBooking_No, sCust_Name, sHHK_Mobile, sURL, sShip_Method, sShip_Type, sPOL, sETD, sPOD, sETA, sFCL_LCL, sCNTR_Qty);

                        sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sHHK_Mobile, sContens, "82");
                        Application.DoEvents();
                    }


                }
               
            }
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                string sResult;

                //=====
                if (pop_Cust_ID.Text == "")
                {
                    txt_Cust_Name.Text = "";
                    //txt_PIC_ID.Focus();
                    return;
                }

                //=====
                cmd_Caution.Visible = false;

                dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    if (pop_Cust_ID.Text == "TEMPSHIP")
                    {
                        txt_Cust_Name.Text = "등록전 코드";
                        txt_Cust_Name.Properties.ReadOnly = false;
                        txt_Cust_Name.Focus();

                        txt_PIC_Name.Properties.ReadOnly = false;
                        return;
                    }
                    else
                    {
                        txt_Cust_Name.Properties.ReadOnly = true;
                        txt_PIC_Name.Properties.ReadOnly = false;
                    }

                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                    pop_FM_Sales.Text = dt_1.Rows[0]["SALESMAN"].ToString();
                    pop_FM_Sales_Leave(null, null);

                    dt_1.Clear();

                    dt_1 = f_co_cust_1.get_CUST_1(pop_Cust_ID.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        pop_PIC_ID.Text = dt_1.Rows[0]["SEQ"].ToString();
                        txt_PIC_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                        txt_Cust_TEL.Text = dt_1.Rows[0]["PIC_TEL"].ToString();
                        txt_Cust_FAX.Text = dt_1.Rows[0]["PIC_FAX"].ToString();
                        txt_Cust_EMail.Text = dt_1.Rows[0]["PIC_MAIL"].ToString();

                        //=====
                        if (dtm_Pickup_TM.Text.Trim() == "")
                        {
                            dt_2 = f_co_cust_3.get_Full_CUST3(pop_Cust_ID.Text.Trim(), "01");
                            if (dt_2.Rows.Count > 0)
                            {
                                txt_Place_Seq.Text = "01";
                                txt_Place_TEL.Text = dt_2.Rows[0]["PIC_TEL"].ToString();
                                txt_Place_PIC.Text = dt_2.Rows[0]["PIC_NAME"].ToString();
                                txt_Place_Addr.Text = dt_2.Rows[0]["PICKUP_PLACE"].ToString();
                            }
                            dt_2.Dispose();
                        }
                    }

                    //===== Truck, Clearance, Insurance 업체 표시
                    dr_1 = f_co_cust_4.get_CUST_4(pop_Cust_ID.Text);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        pop_Truck.Text = dr_1["TRUCK"].ToString();
                        txt_Truck_Name.Text = dr_1["TRUCK_COMP"].ToString();
                        pop_Clearance.Text = dr_1["CUSTOMS"].ToString();
                        txt_Clearance_Name.Text = dr_1["CUSTOMS_COMP"].ToString();
                        pop_Insurance.Text = dr_1["INSU"].ToString();
                        txt_Insurance_Name.Text = dr_1["INSU_COMP"].ToString();
                    }
                    dr_1.Close();

                    //===== Truck PIC 정보 표시
                    dt_3 = f_co_cust_1.get_CUST_1(pop_Truck.Text.Trim());

                    if (dt_3.Rows.Count > 0)
                    {
                        pop_Truck_PIC_ID.Text = dt_3.Rows[0]["SEQ"].ToString();
                        txt_Truck_PIC_Name.Text = dt_3.Rows[0]["PIC_NAME"].ToString();
                        txt_Truck_PIC_Email.Text = dt_3.Rows[0]["PIC_MAIL"].ToString().Trim();
                    }


                    //===== Caution 표시
                    sResult = f_co_cust_5.get_Cust5(pop_Cust_ID.Text);
                    if (sResult == "Y") cmd_Caution.Visible = true;

                    //pop_PIC_ID.Focus();

                    //===== Job Process 표시
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to New job Process it...?   ", "[ New job Process ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        //pop_PIC_ID.Focus();
                        return;
                    }
                    else
                    {
                        display_1_Job_Process_Check(pop_Cust_ID.Text.Trim());
                        cmd_DB_Sync.Visible = false;

                        txt_J_CUST_ID.Text = pop_Cust_ID.Text.Trim();
                        txt_J_CUST_Name.Text = txt_Cust_Name.Text;
                    }
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Cust_Name.Text = "";
                    //pop_Cust_ID.Focus();
                }


                txt_Preview_Eng_Name.Text = "";
                txt_Preview_Business_No.Text = "";
                mem_Preview_Addr1.Text = "";
                mem_Preview_E_Addr1.Text = "";

                //txt_Preview_Addr1.Text = "";
                //txt_Preview_Addr2.Text = "";
                //txt_Preview_Addr3.Text = "";
                //txt_Preview_Addr4.Text = "";
                //txt_Preview_Addr5.Text = "";
                //txt_Preview_E_Addr1.Text = "";
                //txt_Preview_E_Addr2.Text = "";
                //txt_Preview_E_Addr3.Text = "";
                //txt_Preview_E_Addr4.Text = "";
                //txt_Preview_E_Addr5.Text = "";


                dt_1.Dispose();
            }
        }

        private void cmd_CIPL_Img_Click(object sender, EventArgs e)
        {
            //=====
            //int iPos;

            //=====
            if (txt_CIPL_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ CI/PL Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {                   
                    txt_CIPL_File.Text = _fileDialog.FileName;
                    txt_CIPL_F_Name.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_Customs_Img_Click(object sender, EventArgs e)
        {
            //=====
            //int iPos;

            //=====
            if (txt_Customs_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ CI/PL Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {                    
                    txt_Customs_File.Text = _fileDialog.FileName;
                    txt_Customs_F_Name.Text = _fileDialog.SafeFileName;                 
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_CIPL_Img_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                    sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPL_DIR != "" && sCIPL_F_Name != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Invoice Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void cmd_Customs_Img_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCustoms_DIR = "", sCustoms_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                    sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCustoms_DIR != "" && sCustoms_F_Name != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Invoice Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void cmd_Img_All_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "", sCustoms_DIR = "", sCustoms_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                    sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                    sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                    sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPL_DIR != "" && sCIPL_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                //=====                
            }

            //=====
            if (sCustoms_DIR != "" && sCustoms_F_Name != "")
            {
                //=====                
                if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();


            }

        }
        
        private void cmd_vietnam_Biz_Send_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sUser_EName = "", sURL, sMobile_No = "", sBooking_No = "", sUser_ID = "", sContry_Code = ""; 
            string sGetDate = "", sGetTime = "", sShip_Method = "";
            string sSR_Date = "";

            DateTime now;
            now = DateTime.Now;
            string sDayofWeek = now.DayOfWeek.ToString().Trim();
            int iHour = now.Hour;

            //===== 토요일, 일요일에는 알림톡을 발송하지 않습니다.
            if (sDayofWeek == "Saturday" || sDayofWeek == "Sunday")
                return;

            //===== 10시부터 17시까지만 알림톡 수신
            if (iHour < 10 || iHour > 16)
                return;           

            //=====
            if (txt_B_REF_No.Text.Trim() == "")
                return;

            //=====
            SqlDataReader dr_1;

            //=====
            sBooking_No = txt_B_REF_No.Text.Trim();

            //===== 이미 전송 Check
            dr_1 = f_web_biz_send_vietnam.get_Web_Biz_Send(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                return;
            }
            dr_1.Close();

            //===== CI/PL 업로드된 건만 발송
            dr_1 = f_om_booking.get_Booking_1(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                if (dr_1["CIPL_DATE"].ToString().Trim() == "" || dr_1["CIPL_DATE"].ToString().Trim() == null)
                {
                    dr_1.Close();
                    return;
                }
                else
                {
                    sSR_Date = Common.convert_Full_DateTime(dr_1["CIPL_DATE"].ToString().Trim());
                }
            }
            dr_1.Close();     

            //===== Backup Office 선별 발송
            //if (pop_FM_CS.Text.Trim() == "LYH" || pop_FM_CS.Text.Trim() == "PMH" || pop_FM_CS.Text.Trim() == "JJ" || pop_FM_CS.Text.Trim() == "SWJ1") //===== 임용현, 박미희, 정진, 서원재는 한국 백오피스 직원에게 전송
            //    dr_1 = f_co_user.Get_USER_Sales("61");
            //else
            //    dr_1 = f_co_user.Get_USER_Sales("71");

            //===== 해상 인바운드 모든건 국내 백오피스로 변경 [2019.06.21 이소영 부장 요청]
            dr_1 = f_co_user.Get_USER_Sales("61");


            //dr_1 = f_co_user.get_USER_SALESMAN("EVAN");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sGetDate = Common.GetSystemDate_2().Substring(0, 4) + "-" + Common.GetSystemDate_2().Substring(4, 2) + "-" + Common.GetSystemDate_2().Substring(6, 2);
                    sGetTime = Common.GetSystemDate_2().Substring(8, 2) + ":" + Common.GetSystemDate_2().Substring(10, 2) + ":" + Common.GetSystemDate_2().Substring(12, 2);
                    sUser_ID = dr_1["USER_ID"].ToString().Trim();
                    sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                    sUser_EName = dr_1["USER_ENAME"].ToString().Trim().Replace("-", "");
                    //== 실제
                    sURL = "F*MOLS 바로가기^WL^" +
                           "http://61.33.194.130:8900/";
                    //=====
                    if (sMobile_No != "")
                    {
                        if (cbo_Ship_Method.Text == "OCEAN")
                            sShip_Method = "SEA Inbound";
                        else
                            sShip_Method = "AIR Inbound";

                        //===== Backup Office 선별 발송
                        //if (sUser_ID == "MOON" || pop_FM_CS.Text.Trim() == "LYH" || pop_FM_CS.Text.Trim() == "PMH" || pop_FM_CS.Text.Trim() == "JJ" || pop_FM_CS.Text.Trim() == "SWJ1") //===== 임용현, 박미희, 정진, 서원재는 한국 백오피스 직원에게 전송
                        //    sContry_Code = "82";
                        //else
                        //    sContry_Code = "84";
                        sContry_Code = "82";


                        sResult = f_kakaotalk.save_KaKaoTalk_OMS_vietnam(sUser_EName, sBooking_No, sMobile_No, sURL, sShip_Method, sGetDate, sGetTime, sContry_Code, sSR_Date);
                        Application.DoEvents();
                        
                    }
                }
                sResult = f_web_biz_send_vietnam.save_Web_Biz_Send(sBooking_No, "등록");

            }
            dr_1.Close();
        }

        private void pop_Dli_Port_Code_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ DELIVERY SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Dli_Port_Code.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Dli_Port_Code.Text.Trim();
            }
        }

        private void pop_Dli_Port_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Dli_Port_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_Dli_Port_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Dli_Port_Code.Text == "") { txt_Dli_Port_Name.Text = ""; return; }

            if (pop_Dli_Port_Code.Text == "ILAND")
            {
                txt_Dli_Port_Name.Properties.ReadOnly = false;
                txt_Dli_Port_Name.Focus();
                return;
            }
            else txt_Dli_Port_Name.Properties.ReadOnly = true;

            dt_1 = f_co_sea_port.get_SEA_Port(pop_Dli_Port_Code.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                txt_Dli_Port_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Dli_Port_Code.Text = "";
                txt_Dli_Port_Name.Text = "";
                //pop_POD.Focus();
            }
            dt_1.Dispose();
        }

        private void dtm_Dli_ETA_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Dli_ETA.Text != "")
            {
                if (dtm_Dli_ETA.Text.Substring(0, 1) == "0" || dtm_Dli_ETA.Text.Substring(0, 1) == "_") dtm_Dli_ETA.EditValue = null;
            }
        }

        //===== 고객에게 알림톡 발송
        private void cmd_Katalk_Send_Click(object sender, EventArgs e)
        {
            string sResult = "", sMobile_No = "", sMobile_No_Customer = "", sContens = "", sSend_Check = "", sBooking_No = "", sBiz_Talk = "", sSales_Man_Name = "", sPosition_ID = "", sPosition_Name = "";
            string sBiztalk_Single = "N", sCountry_Customer = "82";

            SqlDataReader dr_CUST1;

            sBooking_No = txt_B_REF_No.Text.Trim();

            if (txt_B_REF_No.Text.Trim() == "")
            {
                XtraMessageBox.Show("Booking number is required.... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //===== 이미 전송되었는지 Check
            dr_1 = f_web_biz_send_customer.get_Web_Biz_Send_Customer(sBooking_No);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                //XtraMessageBox.Show("You have already been sent..... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return; //==== 이미 발송된 건은 처리하지 않음
            }
            dr_1.Close();

            //DialogResult sYesNo = XtraMessageBox.Show("부킹 정보 알림톡을 고객에게 전송하시겠습니까?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            //if (sYesNo.ToString() == "Cancel")
            //    return;                                  

            if (pop_Cust_ID.Text.Trim() != "")
            {
                //===== 로그인 정보 가져오기
                dr_1 = f_co_user.get_USER(Common.comVarUserID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sMobile_No = dr_1["MOBILE"].ToString().Trim().Replace("-", "");
                    sBiz_Talk = dr_1["BIZ_TALK"].ToString().Trim().Replace("-", "");
                    sSales_Man_Name = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                    sPosition_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                }
                dr_1.Close();

                dr_1 = f_co_position.get_Position_1(sPosition_ID);
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    sPosition_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                }
                dr_1.Close();

                //===== 알림톡 Single 여부 체크 & 알림톡 사용안함 체크
                dr_CUST1 = f_co_customer.get_Customer_1(pop_Cust_ID.Text.Trim());
                if (dr_CUST1.HasRows)
                {
                    dr_CUST1.Read();
                    sBiztalk_Single = dr_CUST1["BIZTALK_SINGLE"].ToString().Trim();

                    if (dr_CUST1["BIZTALK_NOTUSED"].ToString().Trim() == "Y")
                    {
                        dr_CUST1.Close();
                        return;
                    }
                }
                dr_CUST1.Close();



                //===== 고객에게 발송
                string sCS_PIC = "", sCS_Position_ID = "", sCS_Position_Name= "";

                if (sBiztalk_Single == "Y")
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim(), pop_PIC_ID.Text.Trim());
                else
                    dr_CUST1 = f_co_cust_1.get_CUST1_DR(pop_Cust_ID.Text.Trim());
                if (dr_CUST1.HasRows)
                {
                    while (dr_CUST1.Read())
                    {
                        //===== Sea Inbound = Y && 알림톡 = Y && Cell Phone 존재
                        if (dr_CUST1["P_SI"].ToString().Trim() == "Y" && dr_CUST1["P_KATALK"].ToString().Trim() == "Y" && dr_CUST1["PIC_CELL_PHONE"].ToString().Trim() != "")
                        {
                            sSend_Check = "Y"; //===== 고객에게 발송

                            sMobile_No_Customer = dr_CUST1["PIC_CELL_PHONE"].ToString().Trim().Replace("-", "").Replace(" ", ""); 
                          
                            if (dr_CUST1["PIC_COUNTRY"].ToString().Trim() != "")
                                sCountry_Customer = dr_CUST1["PIC_COUNTRY"].ToString().Trim();
                            else
                                sCountry_Customer = "82";

                            sContens = "안녕하세요. \n";
                            sContens = sContens + "포맨해운항공(주) / " + sSales_Man_Name + " " + sPosition_Name + "입니다.\n";
                            sContens = sContens + "귀사의 부킹을 하기와 같이 접수하였으니 참고 바랍니다.\n";
                            sContens = sContens + "문의 사항은 담당자에게 유선 및 이메일로 전달해주세요.\n\n";
                            sContens = sContens + " ▶ OMS NO : " + sBooking_No + "\n";
                            if (txt_Shipper_Name.Text.Trim() != "") //===== 서민성 과장 요청으로 추가 [2020-04-28]
                                sContens = sContens + " ▶ SHIPPER : " + txt_Shipper_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ CONSIGNEE : " + txt_Cust_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ VESSEL : " + txt_Vessel.Text.Trim() + " \n";
                            sContens = sContens + " ▶ VOYAGE : " + txt_Voyage.Text.Trim() + " \n";
                            sContens = sContens + " ▶ POL : " + txt_POL_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ ETD : " + dtm_Port_1_ETD.Text.Trim() + " \n";
                            sContens = sContens + " ▶ POD : " + txt_POD_Name.Text.Trim() + " \n";
                            sContens = sContens + " ▶ ETA : " + dtm_Port_1_ETA.Text.Trim() + " \n";                                                      
                            sContens = sContens + " ▶ CARGO TYPE\n";
                            
                            if (cbo_Fcl_Lcl.Text.Trim() == "LCL")
                            {
                                sContens = sContens + "   - CONTAINER TYPE : LCL \n";
                                if (txt_PKG_QTY.Text.Trim() != "")
                                    sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                                if (txt_G_WT.Text.Trim() != "")
                                    sContens = sContens + "   - WEIGHT : " + txt_G_WT.Text.Trim() + " KGS \n";
                                if (txt_Dimension.Text.Trim() != "")
                                    sContens = sContens + "   - CBM : " + txt_Dimension.Text.Trim() + " \n";
                            }
                            else if (cbo_Fcl_Lcl.Text.Trim() == "FCL")
                            {                                
                                sContens = sContens + "   - CONTAINER TYPE : FCL \n";
                                if (txt_CNTR_QTY.Text.Trim() != "" && rad_FCL.Checked == true)
                                    sContens = sContens + "   - SIZE : " + txt_CNTR_QTY.Text.Trim() + " \n";
                                //===== 서민성 과장 요청으로 추가 [2020-04-28]
                                if (txt_PKG_QTY.Text.Trim() != "")
                                    sContens = sContens + "   - PKGS : " + txt_PKG_QTY.Text.Trim() + " " + cbo_UNIT.Text.Trim() + "\n";
                            }                                                                                                         

                            sCS_PIC = "";
                            sCS_Position_ID = "";
                            sCS_Position_Name = "";
                            //===== 로그인 정보 가져오기
                            dr_1 = f_co_user.get_USER(pop_FM_CS.Text.Trim());
                            if (dr_1.HasRows)
                            {
                                dr_1.Read();                              
                                sCS_PIC = dr_1["USER_KNAME"].ToString().Trim().Replace("-", "");
                                sCS_Position_ID = dr_1["POSITION_ID"].ToString().Trim().Replace("-", "");
                            }
                            dr_1.Close();

                            dr_1 = f_co_position.get_Position_1(sCS_Position_ID);
                            if (dr_1.HasRows)
                            {
                                dr_1.Read();
                                sCS_Position_Name = dr_1["POSITION_NAME"].ToString().Trim().Replace("-", "").Replace(" ", "");
                            }
                            dr_1.Close();

                            sContens = sContens + " ▶ CS PIC : " + sCS_PIC + " " + sCS_Position_Name;

                            sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No_Customer, sContens, sCountry_Customer);

                            Application.DoEvents();

                        }
                    }
                }
                dr_CUST1.Close();


                if (sBiz_Talk == "Y" && sMobile_No != "" && sSend_Check == "Y")
                {
                    //===== 업무 담당자에게 발송                    
                    sResult = f_kakaotalk.save_KaKaoTalk_OMS_SEA_Out_Customer_2(sMobile_No, sContens, "82");
                    Application.DoEvents();
                }

            }


            if (sSend_Check == "Y")
            {
                sResult = f_web_biz_send_customer.save_Web_Biz_Send_Customer(sBooking_No, "등록");
                XtraMessageBox.Show("알림톡이 고객에게 발송되었습니다...!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                XtraMessageBox.Show("알림톡 발송 가능한 고객이 설정되지 않았습니다... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void txt_Truck_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Truck_Title.Text.Trim())
                {
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_Truck_DESC.Text.Trim(), "TWO"); break; }       
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help3_View.Focus();
            }
        }

        private void grd_Help3_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help3_View.FocusedRowHandle;
            if (rowHandle >= 0)
                sCode = grd_Help3_View.GetRowCellValue(rowHandle, col_CODE3).ToString().Trim();

            //=====
            switch (lbl_Truck_Title.Text.Trim())
            {
                case "[ TRUCKER PIC CODE ]": { pop_Truck_PIC_ID.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            ////=====
            pop_Cust_ID.ClosePopup();
            pop_Truck.ClosePopup();
            pop_Truck_PIC_ID.ClosePopup();
            pop_Clearance.ClosePopup();
            pop_Insurance.ClosePopup();

            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Carr.ClosePopup();
            pop_CoLoad.ClosePopup();
            pop_POD_Agent.ClosePopup();
            pop_POL_Agent.ClosePopup();

            pop_Item.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_FM_OP.ClosePopup();
            pop_FM_CS.ClosePopup();
            pop_UP.ClosePopup();

            pop_Down.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_Cnee.ClosePopup();

            pop_Port_1_From.ClosePopup();
            pop_Port_2_From.ClosePopup();
            pop_Port_3_From.ClosePopup();

            pop_Port_1_To.ClosePopup();
            pop_Port_2_To.ClosePopup();
            pop_Port_3_To.ClosePopup();


            pop_Final_D.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void cmd_Truck_Order_Click(object sender, EventArgs e)
        {
            string sqlText = "", sContens = "", sETA = "", sATA = "", sResult = "", sSubject = "";
            string sStart_Area = "", sEnd_Area = "";
            string sInbound_DOC_Dir = "", sInbound_DOC_Name = "", sInbound_DOC2_Dir = "", sInbound_DOC2_Name = "";

            //===== Truck Order Web Site ID 발급 업체
            if (pop_Truck.Text != "HAN708" && pop_Truck.Text != "SAM309" && pop_Truck.Text != "YSLO01" && pop_Truck.Text != "DHCO01" && pop_Truck.Text != "DUG001" && pop_Truck.Text != "HILO01" && pop_Truck.Text != "SOZL01" && pop_Truck.Text != "SOZL02")
            {
                XtraMessageBox.Show("한트럭, 삼익물류, 와이에스엘로지텍, 디에이치엘컨시스, 덕원종합물류, 하이로지스틱스 \n 업체만 [Truck Order]를 통해 오더전송이 가능합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //===== 트럭업체로 픽업 요청 메일 발송
            dr_1 = f_co_cust_1.get_CUST1_Truck_Order(pop_Truck.Text.Trim());
            if (!dr_1.HasRows)
            {
                if (txt_Truck_PIC_Email.Text == "")
                {
                    dr_1.Close();
                    XtraMessageBox.Show("Trucker e*Mail이 존재하지 않습니다.   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            dr_1.Close();

            if (dtm_Pickup_TM.Text.Replace("-", "").Replace("_", "").Replace(" ", "") == "")
            {
                XtraMessageBox.Show("도착 요청일이 없습니다.   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //===== Booking Data 저장
            Save_Before_TruckOrder();


            DialogResult sYesNo = XtraMessageBox.Show("트럭업체로 픽업 요청 메일을 발송할까요 ?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;
                        
            //sSubject = "[Order No : " + txt_B_REF_No.Text.Trim() + "] 픽업 요청 드립니다. ";


            sSubject = "[" + txt_B_REF_No.Text.Trim() + " / 포맨, " + txt_Truck_Name.Text.Trim() + "] " + dtm_Pickup_TM.Text + " 도착 / ";

            if (txt_Place_Addr.Text.Trim() != "")
            {
                if (txt_Place_Addr.Text.Trim().IndexOf(" ") != -1)
                    sStart_Area = txt_Place_Addr.Text.Substring(0, txt_Place_Addr.Text.IndexOf(" ") - 1);
                else
                    sStart_Area = txt_Place_Addr.Text.Trim();
            }
            else
            {
                sStart_Area = pop_UP.Text.Trim();
            }

            if (txt_Bring_Addr.Text.Trim() != "")
            {
                if (txt_Bring_Addr.Text.Trim().IndexOf(" ") != -1)
                    sEnd_Area = txt_Bring_Addr.Text.Substring(0, txt_Bring_Addr.Text.IndexOf(" ") - 1);
                else
                    sEnd_Area = txt_Bring_Addr.Text.Trim();
            }
            else
            {
                sEnd_Area = pop_Down.Text.Trim();
            }

            sSubject = sSubject + sStart_Area + " - " + sEnd_Area + " 배차 / ";

            if (rad_FCL.Checked == true)
                sSubject = sSubject + "FCL / ";
            else
                sSubject = sSubject + "LCL / ";

            sSubject = sSubject + txt_Cust_Name.Text.Trim() + " / ";

            sSubject = sSubject + "POL : " + txt_POL_Name.Text.Trim() + " / ";

            sSubject = sSubject + "ETA : " + dtm_Port_1_ETA.Text.Trim();


            //=====
            sContens = "<font size=2 face=Tahoma>";
            sContens = sContens + " 안녕하십니까? <br/> 포맨해운항공 " + txt_FM_CS_Name.Text + "입니다. <br/><br/>";
            sContens = sContens + " 아래 도착 요청 정보를 확인해주세요. <br/><br/>";

            sContens = sContens + " ▶ 도착 요청일 : " + dtm_Pickup_TM.Text + " " + txt_Pickup_Time.Text + "<br/><br/>";

            sContens = sContens + " ▶ 픽업지 정보 <br/>";
            sContens = sContens + "  - 업체명 : " + txt_Up_Name.Text + "<br/>";
            sContens = sContens + "  - 주소 : " + txt_Place_Addr.Text + "<br/>";
            sContens = sContens + "  - 담당자명 : " + txt_Place_PIC.Text + "<br/>";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Place_TEL.Text + "<br/><br/>";

            sContens = sContens + " ▶ 하차지 정보 <br/>";
            sContens = sContens + "  - 업체명 : " + txt_Down_Name.Text + "<br/>";
            sContens = sContens + "  - 주소 : " + txt_Bring_Addr.Text + "<br/>";
            sContens = sContens + "  - 담당자명 : " + txt_Bring_PIC.Text + "<br/>";
            sContens = sContens + "  - 담당자 연락처 : " + txt_Bring_TEL.Text + "<br/><br/>";

            sContens = sContens + " ▶ 화물 정보 <br/>";
            sContens = sContens + "  - 화주명 : " + txt_Cust_Name.Text + "<br/>";
            sContens = sContens + "  - 선사 : " + txt_Carr_Name.Text + "<br/>";            
            sContens = sContens + "  - POL/POD : " + txt_POL_Name.Text.Trim() + " / " + txt_POD_Name.Text.Trim() + "<br/>";
            sContens = sContens + "  - ETA : " + dtm_Port_1_ETA.Text.Trim() + "<br/>";
            sContens = sContens + "  - 규격/수량 : " + txt_PKG_QTY.Text + " " + cbo_UNIT.Text + "<br/>";
            sContens = sContens + "  - 중량 : " + txt_G_WT.Text + " KGS<br/>";
            sContens = sContens + "  - Remark <br/>";
            sContens = sContens + " " + mom_Remark.Text.Replace("\r\n", "<br/> ");
            
            //===== 업로드 문서 정보 가져오기
            dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();               
                sInbound_DOC_Dir = dr_1["inbound_doc_dir"].ToString();
                sInbound_DOC_Name = dr_1["inbound_doc_f_name"].ToString();
                sInbound_DOC2_Dir = dr_1["inbound_doc2_dir"].ToString();
                sInbound_DOC2_Name = dr_1["inbound_doc2_f_name"].ToString();

            }
            dr_1.Close();

            if (sInbound_DOC_Dir != "" && sInbound_DOC_Name != "")
            {
                sContens = sContens + "<br/>";
                sContens = sContens + " ▶ Delivery Order Image : " + " <a href='http://203.242.219.180:8100/document/" + sInbound_DOC_Dir + "/" + sInbound_DOC_Name + "' target='_blank'>[Click]</a>";
                sContens = sContens + "<br/>";
            }

            if (sInbound_DOC2_Dir != "" && sInbound_DOC2_Name != "")
            {
                sContens = sContens + "<br/>";
                sContens = sContens + " ▶ Import Permit Image : " + " <a href='http://203.242.219.180:8100/document/" + sInbound_DOC2_Dir + "/" + sInbound_DOC2_Name + "' target='_blank'>[Click]</a>";
                sContens = sContens + "<br/>";
            }

            sContens = sContens + "<br/><br/>" + " 운송 정보는 Truck 운송 정보 등록 사이트에 등록해주세요.";
            sContens = sContens + "<br/> Truck 운송 정보 등록 사이트 URL : <a href='http://fmols.co.kr/truck' target='_blank'>http://fmols.co.kr/truck</a>";
            sContens = sContens + "<br/><br/>감사합니다. ";
            sContens = sContens + "</font>";

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            //===== Customer Management에 Truck 업체 오더 메일이 선택되어 있다면 해당 정보를 사용하고 아닌 경우 설정되어 있는 메일 주소로 발송
            dr_1 = f_co_cust_1.get_CUST1_Truck_Order(pop_Truck.Text.Trim());
            if (dr_1.HasRows)
            {
                //===== Customer Management 에 트럭 오더 정보가 등록되어 있는경우 다중 발송 진행
                while (dr_1.Read())
                {
                    if (dr_1["pic_mail"].ToString().Trim() != "")
                        sResult = Mail_Send_Truck_Order(dr_1["pic_mail"].ToString().Trim(), sContens, sSubject, txt_B_REF_No.Text);
                }
            }
            else
            {
                //===== 기재되어 있는 메일 주소로 1명 발송
                sResult = Mail_Send_Truck_Order(txt_Truck_PIC_Email.Text, sContens, sSubject, txt_B_REF_No.Text);
            }
            dr_1.Close();

            //===== 담당자에게 발송 (확인 메일)
            //if (Common.comVarUserEMail != "")
            //    sResult = Mail_Send_Truck_Order(Common.comVarUserEMail, sContens, sSubject, txt_B_REF_No.Text);

            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();

            if (sResult == "OK")
            {
                XtraMessageBox.Show("메일 발송 완료 !!!   ", "[ Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                cmd_Search_Click(null, null);   
            }
            else
            {
                XtraMessageBox.Show("메일 발송 실패 !!!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }


        public static string Mail_Send_Truck_Order(string sMailAddress, string sOutlook_Body, string sSubject, string sB_REF_No)
        {
            string sResult, sFromName;
            MailMessage mail = new MailMessage();
            
            if (Common.comVarUser_E_Name != "")
                sFromName = Common.comVarUser_E_Name;
            else
                sFromName = "FORMAN SYSTEM";

            //===== 메일 송신자
            if (Common.comVarUserEMail != "")
                mail.From = new MailAddress(Common.comVarUserEMail, sFromName, System.Text.Encoding.UTF8);
            else
                mail.From = new MailAddress("FORMAN_SYSTEM@iforman.co.kr", sFromName, System.Text.Encoding.UTF8);

            //===== 메일 수신자
            mail.To.Add(sMailAddress);
            if (Common.comVarUserEMail!="")
                mail.CC.Add(Common.comVarUserEMail);

            //===== 메일 제목
            mail.Subject = sSubject;

            mail.IsBodyHtml = true;

            mail.Body = sOutlook_Body;

            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");

            try
            {
                //=====
                SmtpServer.Send(mail);

                //===== 픽업 오더 발송 날짜 저장
                sResult = f_om_booking.update_Truck_Order_Date(sB_REF_No.Trim());

                return "OK";
            }
            catch (SmtpException)
            {
                //=====                                
                return "ERROR";
            }
            finally
            {
                mail.Dispose();
            }

        }

        private void cmd_Inbound_Doc_Img_Click(object sender, EventArgs e)
        {           
            //=====
            if (txt_Inbound_Doc_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ Delivery Order Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {                   
                    txt_Inbound_Doc_File.Text = _fileDialog.FileName;
                    txt_Inbound_Doc_F_Name.Text = _fileDialog.SafeFileName;                    
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_Inbound_Doc2_Img_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_Inbound_Doc2_File.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ Import Permit Image ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_Inbound_Doc2_File.Text = _fileDialog.FileName;
                    txt_Inbound_Doc2_F_Name.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 문서 이미지가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_Inbound_Doc_Img_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sInbound_Doc_DIR = "", sInbound_Doc_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sInbound_Doc_DIR = dr_1["INBOUND_DOC_DIR"].ToString().Trim();
                    sInbound_Doc_F_Name = dr_1["INBOUND_DOC_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sInbound_Doc_DIR != "" && sInbound_Doc_F_Name != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Delivery Order Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void cmd_Inbound_Doc2_Img_DEL_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sInbound_Doc2_DIR = "", sInbound_Doc2_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sInbound_Doc2_DIR = dr_1["INBOUND_DOC2_DIR"].ToString().Trim();
                    sInbound_Doc2_F_Name = dr_1["INBOUND_DOC2_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sInbound_Doc2_DIR != "" && sInbound_Doc2_F_Name != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it(Image File)...?   ", "[ Import Permit Image Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                if (File.Exists(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name) == true)
                {
                    File.Delete(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name); Application.DoEvents();
                }

                sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC2"); Application.DoEvents();

                //=====
                cmd_Search_Click(null, null);
            }
        }

        //===== 이미지 열기
        private void view_Image(string sFlag, string sArg_No)
        {
            //=====
            string sCIPL_DOC_Dir = "", sCIPL_DOC_Name = "";
            string sCustoms_DOC_Dir = "", sCustoms_DOC_Name = "";
            string sCustoms2_DOC_Dir = "", sCustoms2_DOC_Name = "";
            string sInbound_DOC_Dir = "", sInbound_DOC_Name = "";
            string sInbound2_DOC_Dir = "", sInbound2_DOC_Name = "";
            string sDocument_Dir = "";

            //===== 웹으로 가져오기   
            //string sDocument_Web_Path = @"http://203.242.219.180:8100/document/";

            //=====
            SqlDataReader dr_1 = null;
            dr_1 = f_om_booking.get_Booking_1(sArg_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sCIPL_DOC_Dir = dr_1["cipl_dir"].ToString();
                sCIPL_DOC_Name = dr_1["cipl_f_name"].ToString();
                sCustoms_DOC_Dir = dr_1["customs_dir"].ToString();
                sCustoms_DOC_Name = dr_1["customs_f_name"].ToString();
                sCustoms2_DOC_Dir = dr_1["customs2_dir"].ToString();
                sCustoms2_DOC_Name = dr_1["customs2_f_name"].ToString();
                sInbound_DOC_Dir = dr_1["inbound_doc_dir"].ToString();
                sInbound_DOC_Name = dr_1["inbound_doc_f_name"].ToString();
                sInbound2_DOC_Dir = dr_1["inbound_doc2_dir"].ToString();
                sInbound2_DOC_Name = dr_1["inbound_doc2_f_name"].ToString();

            }
            dr_1.Close();

            //===== Document View 화면 Call

            if (sFlag == "CIPL")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCIPL_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCIPL_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCIPL_DOC_Name);
                }

                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCIPL_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCIPL_DOC_Name);

            }
            else if (sFlag == "CUSTOMS")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sCustoms_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sCustoms_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
                }
                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCustoms_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
            }          
            else if (sFlag == "INBOUND")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sInbound_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sInbound_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sInbound_DOC_Name);
                }
                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCustoms_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
            }
            else if (sFlag == "INBOUND2")
            {
                //===== 네트워크 접속으로 가져오기
                sDocument_Dir = sDocument_Path + sInbound2_DOC_Dir + @"\";
                if (File.Exists(sDocument_Dir + sInbound2_DOC_Name) == true)
                {
                    //=====
                    System.Diagnostics.Process.Start(sDocument_Dir + sInbound2_DOC_Name);
                }
                //===== 웹으로 가져오기                
                //sDocument_Dir = sDocument_Web_Path + sCustoms_DOC_Dir + @"/";
                //System.Diagnostics.Process.Start(sDocument_Dir + sCustoms_DOC_Name);
            }
           
        }

        private void txt_CIPL_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_CIPL_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CIPL", txt_B_REF_No.Text.Trim());
            }
        }

        private void txt_Customs_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_Customs_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS", txt_B_REF_No.Text.Trim());
            }
        }

        private void txt_Inbound_Doc_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_Inbound_Doc_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("INBOUND", txt_B_REF_No.Text.Trim());
            }
        }

        private void txt_Inbound_Doc2_File_DoubleClick(object sender, EventArgs e)
        {
            if (txt_Inbound_Doc2_File.Text.Trim() != "" && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("INBOUND2", txt_B_REF_No.Text.Trim());
            }           
        }

        private void cmd_Apply_Click(object sender, EventArgs e)
        {
            string sResult;

            //===== 파일 위치 정보 초기화
            listView1.Items.Clear();
            treeView1.Nodes.Clear();

            //===== 파일 위치 정보 가져오기
            if (txtPath.Text != "")
                ListDirectory(treeView1, txtPath.Text);

            if (txtPath2.Text != "")
                ListDirectory(treeView1, txtPath2.Text);

            if (txtPath3.Text != "")
                ListDirectory(treeView1, txtPath3.Text);

            //===== 정상적인 폴더라면 User Table 에 저장 합니다.
            if (txtPath.Text != "")
            {
                var rootDirectoryInfo = new DirectoryInfo(txtPath.Text);
                if (rootDirectoryInfo.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url1(Common.comVarUserID, txtPath.Text);
                }
            }

            if (txtPath2.Text != "")
            {
                var rootDirectoryInfo2 = new DirectoryInfo(txtPath2.Text);
                if (rootDirectoryInfo2.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url2(Common.comVarUserID, txtPath2.Text);
                }
            }

            if (txtPath3.Text != "")
            {
                var rootDirectoryInfo3 = new DirectoryInfo(txtPath3.Text);
                if (rootDirectoryInfo3.Exists == true)
                {
                    sResult = f_co_user.update_User_OMS_Url3(Common.comVarUserID, txtPath3.Text);
                }
            } 
        }

        private void ListDirectory(TreeView treeView, string path)
        {
            int iForlder_Root_Index;
            string sFolder_Name;

            var rootDirectoryInfo = new DirectoryInfo(path);

            //===== 폴더 선택 여부 체크
            iForlder_Root_Index = txtPath.Text.LastIndexOf(@"\");
            sFolder_Name = txtPath.Text.Substring(iForlder_Root_Index + 1);

            if (sFolder_Name != "")
            {
                if (rootDirectoryInfo.Exists == true)
                {
                    treeView.Nodes.Add(CreateDirectoryNode(rootDirectoryInfo));
                }
                else
                {
                    XtraMessageBox.Show("폴더가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                }
            }
            else
            {
                XtraMessageBox.Show("폴더를 선택해야 합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }

        }

        private static TreeNode CreateDirectoryNode(DirectoryInfo directoryInfo)
        {
            var directoryNode = new TreeNode(directoryInfo.Name);
            foreach (var directory in directoryInfo.GetDirectories())
                directoryNode.Nodes.Add(CreateDirectoryNode(directory));
            //foreach (var file in directoryInfo.GetFiles())
            //    directoryNode.Nodes.Add(new TreeNode(file.Name));
            return directoryNode;
        }

        private void cmd_Folder_Dialog_Click(object sender, EventArgs e)
        {
            txtPath.Text = OpenFolderDialog(txtPath.Text);   
        }

        private void cmd_Folder_Dialog2_Click(object sender, EventArgs e)
        {
            txtPath2.Text = OpenFolderDialog(txtPath2.Text);
        }

        private void cmd_Folder_Dialog3_Click(object sender, EventArgs e)
        {
            txtPath3.Text = OpenFolderDialog(txtPath3.Text);
        }

        private string OpenFolderDialog(string defaultPath)
        {
            //===== NuGet 패키지 관리자에 패키지 추가 (폴더 선택 다이얼로그)
            //      WindowsAPICodePack-Core
            //      WindowsAPICodePack-Shell

            CommonOpenFileDialog dialog = new CommonOpenFileDialog();
            dialog.IsFolderPicker = true;

            if (dialog.ShowDialog() == CommonFileDialogResult.Ok)
            {
                return dialog.FileName;
            }

            return defaultPath;
        }

        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {
            //=====
            TreeNode current = e.Node;
            string path = current.FullPath;
            string sFolder_Root = "";
            int iForlder_Root_Index;
            string sPath_Num = "1";

            try
            {
                listView1.Items.Clear();

                //===== 디렉토리 목록 표시
                //string[] directories = Directory.GetDirectories(@"D:\" + path);
                //foreach (string directory in directories)
                //{
                //    DirectoryInfo info = new DirectoryInfo(directory);
                //    listView1.Items.Add(info.Name, 4);
                //}

                //===== 파일 목록 표시 (루트 구분)                             
                // 5개 레벨까지 폴더 위치 구분
                if (treeView1.SelectedNode.Level.ToString() == "0")
                    sPath_Num = treeView1.SelectedNode.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "1")
                    sPath_Num = treeView1.SelectedNode.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "2")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "3")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "4")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Parent.Index.ToString();
                else if (treeView1.SelectedNode.Level.ToString() == "5")
                    sPath_Num = treeView1.SelectedNode.Parent.Parent.Parent.Parent.Parent.Index.ToString();

                //===== 3가지 폴더 위치 분류
                if (sPath_Num == "0")
                {
                    iForlder_Root_Index = txtPath.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath.Text.Substring(0, iForlder_Root_Index + 1);
                }
                else if (sPath_Num == "1")
                {
                    iForlder_Root_Index = txtPath2.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath2.Text.Substring(0, iForlder_Root_Index + 1);
                }
                else if (sPath_Num == "2")
                {
                    iForlder_Root_Index = txtPath3.Text.LastIndexOf(@"\");
                    sFolder_Root = txtPath3.Text.Substring(0, iForlder_Root_Index + 1);
                }


                //===== 실제 저장된 위치
                txt_Temp_Address.Text = sFolder_Root + path;

                string[] files = Directory.GetFiles(sFolder_Root + path);

                foreach (string file in files)
                {
                    FileInfo info = new FileInfo(file);
                    string sFile_Ext = info.Extension.ToString();

                    if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                    {
                        switch (sFile_Ext)
                        {
                            case ".pdf":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 0;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".PDF":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 0;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xdw":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 1;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xlsx":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 2;
                                    listView1.Items.Add(item);
                                    break;
                                }
                            case ".xls":
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 2;
                                    listView1.Items.Add(item);
                                    break;
                                }

                            default:
                                {
                                    ListViewItem item = new ListViewItem(info.Name);
                                    item.SubItems.Add(info.LastWriteTime.ToString());
                                    item.SubItems.Add(info.Extension.ToString().Substring(1));
                                    if (info.Length > 1024 * 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}GB", info.Length / 1024 / 1024 / 1024));
                                    else if (info.Length > 1024 * 1024)
                                        item.SubItems.Add(String.Format("{0}MB", info.Length / 1024 / 1024));
                                    else if (info.Length > 1024)
                                        item.SubItems.Add(String.Format("{0}KB", info.Length / 1024));
                                    else
                                        item.SubItems.Add(String.Format("{0}KB", 1));
                                    item.ImageIndex = 3;
                                    listView1.Items.Add(item);
                                    break;
                                }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void listView1_ItemDrag(object sender, ItemDragEventArgs e)
        {
            Server_listView_CIPL.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Inbound_Doc.SelectedItems.Clear();
            Server_listView_Inbound_Doc2.SelectedItems.Clear();           
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_CIPL_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Inbound_Doc.SelectedItems.Clear();
            Server_listView_Inbound_Doc2.SelectedItems.Clear();      
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_Customs_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPL.SelectedItems.Clear();
            Server_listView_Inbound_Doc.SelectedItems.Clear();
            Server_listView_Inbound_Doc2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_Inbound_Doc_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPL.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Inbound_Doc2.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_Inbound_Doc2_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView1.SelectedItems.Clear();
            Server_listView_CIPL.SelectedItems.Clear();
            Server_listView_Customs.SelectedItems.Clear();
            Server_listView_Inbound_Doc.SelectedItems.Clear();
            DoDragDrop(e.Item, DragDropEffects.Copy);
        }

        private void Server_listView_CIPL_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_Customs_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_Inbound_Doc_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_Inbound_Doc2_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void Server_listView_CIPL_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_CIPL.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_CIPL_F_Name.Text = fi.Name;
                            txt_CIPL_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());

                            //===== 백오피스 직원 비즈톡 전송
                            if (chk_Back_Office_Input.Checked == true)
                                cmd_vietnam_Biz_Send_Click(null, null);

                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_CIPL_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_CIPL_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());

                        //===== 백오피스 직원 비즈톡 전송
                        if (chk_Back_Office_Input.Checked == true)
                            cmd_vietnam_Biz_Send_Click(null, null);

                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_Customs_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_Customs.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_Customs_F_Name.Text = fi.Name;
                            txt_Customs_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_Customs_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_Customs_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_Inbound_Doc_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_Inbound_Doc.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_Inbound_Doc_F_Name.Text = fi.Name;
                            txt_Inbound_Doc_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_Inbound_Doc_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_Inbound_Doc_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_Inbound_Doc2_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_Inbound_Doc2.Items.Count == 0)
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files.Length >= 1)
                    {
                        foreach (string file in files)
                        {
                            FileInfo fi = new FileInfo(file);
                            txt_Inbound_Doc2_F_Name.Text = fi.Name;
                            txt_Inbound_Doc2_File.Text = fi.DirectoryName + @"\" + fi.Name;

                            //===== Image Upload
                            saveDocument_Image(txt_B_REF_No.Text.Trim());
                            //=====
                            cmd_Search_Click(null, null);
                        }
                    }
                }
                else
                {
                    if (listView1.SelectedItems.Count != 0)
                    {
                        string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;

                        FileInfo fi = new FileInfo(file);
                        txt_Inbound_Doc2_File.Text = txt_Temp_Address.Text + @"\" + fi.Name;
                        txt_Inbound_Doc2_F_Name.Text = fi.Name;

                        //===== Image Upload
                        saveDocument_Image(txt_B_REF_No.Text.Trim());
                        //=====
                        cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                XtraMessageBox.Show("등록된 문서가 존재합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void Server_listView_CIPL_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_CIPL.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CIPL", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_Customs_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_Customs.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("CUSTOMS", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_Inbound_Doc_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_Inbound_Doc.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("INBOUND", txt_B_REF_No.Text.Trim());
            }
        }

        private void Server_listView_Inbound_Doc2_DoubleClick(object sender, EventArgs e)
        {
            if (Server_listView_Inbound_Doc2.Items.Count > 0 && txt_B_REF_No.Text.Trim() != "")
            {
                view_Image("INBOUND2", txt_B_REF_No.Text.Trim());
            }
        }

        private void listView_Clear_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = DragDropEffects.Copy;
        }

        private void listView_Clear_DragDrop(object sender, DragEventArgs e)
        {
            if (Server_listView_CIPL.SelectedItems.Count != 0)
            {                
                //=====
                string sResult, sCIPL_DIR = "", sCIPL_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                        sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCIPL_DIR != "" && sCIPL_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                    }
                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();
                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_Customs.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sCustoms_DIR = "", sCustoms_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                        sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sCustoms_DIR != "" && sCustoms_F_Name != "")
                {                   
                    //=====                
                    if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                    }
                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }

            if (Server_listView_Inbound_Doc.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sInbound_Doc_DIR = "", sInbound_Doc_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sInbound_Doc_DIR = dr_1["INBOUND_DOC_DIR"].ToString().Trim();
                        sInbound_Doc_F_Name = dr_1["INBOUND_DOC_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sInbound_Doc_DIR != "" && sInbound_Doc_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name); Application.DoEvents();
                    }
                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                   
                }
            }

            if (Server_listView_Inbound_Doc2.SelectedItems.Count != 0)
            {
                //=====
                string sResult, sInbound_Doc2_DIR = "", sInbound_Doc2_F_Name = "";

                //=====
                if (txt_B_REF_No.Text.Trim() != "")
                {
                    dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        sInbound_Doc2_DIR = dr_1["INBOUND_DOC2_DIR"].ToString().Trim();
                        sInbound_Doc2_F_Name = dr_1["INBOUND_DOC2_F_NAME"].ToString().Trim();
                    }
                    dr_1.Close();
                }

                //=====
                if (sInbound_Doc2_DIR != "" && sInbound_Doc2_F_Name != "")
                {                    
                    //=====                
                    if (File.Exists(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC2"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);                    
                }
            }            

            //===== 탐색기에서 선택된 파일 삭제

            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string sDelete_File;
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length >= 1)
                {
                    foreach (string file in files)
                    {
                        FileInfo fi = new FileInfo(file);
                        sDelete_File = fi.DirectoryName + @"\" + fi.Name;

                        //=====
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + fi.Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel")
                        {
                            return;
                        }
                        else
                        {
                            //===== 파일 삭제
                            if (File.Exists(sDelete_File) == true)
                            {
                                File.Delete(sDelete_File);
                                Application.DoEvents();
                            }

                            //===== 파일 리스트 다시 가져오기
                            listView1.Items.Clear();
                            string[] files2 = Directory.GetFiles(fi.DirectoryName);
                            foreach (string file2 in files2)
                            {
                                FileInfo info = new FileInfo(file2);
                                string sFile_Ext = info.Extension.ToString();

                                if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                                {
                                    switch (sFile_Ext)
                                    {
                                        case ".pdf": { listView1.Items.Add(info.Name, 0); break; }
                                        case ".PDF": { listView1.Items.Add(info.Name, 0); break; }
                                        case ".xdw": { listView1.Items.Add(info.Name, 1); break; }
                                        case ".xlsx": { listView1.Items.Add(info.Name, 2); break; }
                                        case ".xls": { listView1.Items.Add(info.Name, 2); break; }

                                        default:
                                            {
                                                listView1.Items.Add(info.Name, 3);
                                                break;
                                            }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            else
            {
                if (listView1.SelectedItems.Count != 0)
                {
                    string sDelete_File;
                    string file = listView1.Items[listView1.FocusedItem.Index].SubItems[0].Text;
                    FileInfo fi = new FileInfo(file);
                    sDelete_File = txt_Temp_Address.Text + @"\" + fi.Name;

                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...?   \n" + fi.Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }
                    else
                    {
                        //===== 파일 삭제
                        if (File.Exists(sDelete_File) == true)
                        {
                            File.Delete(sDelete_File);
                            Application.DoEvents();
                        }

                        //===== 파일 리스트 다시 가져오기
                        listView1.Items.Clear();
                        string[] files2 = Directory.GetFiles(txt_Temp_Address.Text);
                        foreach (string file2 in files2)
                        {
                            FileInfo info = new FileInfo(file2);
                            string sFile_Ext = info.Extension.ToString();

                            if (!info.Attributes.HasFlag(FileAttributes.Hidden))
                            {
                                switch (sFile_Ext)
                                {
                                    case ".pdf": { listView1.Items.Add(info.Name, 0); break; }
                                    case ".PDF": { listView1.Items.Add(info.Name, 0); break; }
                                    case ".xdw": { listView1.Items.Add(info.Name, 1); break; }
                                    case ".xlsx": { listView1.Items.Add(info.Name, 2); break; }
                                    case ".xls": { listView1.Items.Add(info.Name, 2); break; }

                                    default:
                                        {
                                            listView1.Items.Add(info.Name, 3);
                                            break;
                                        }
                                }
                            }
                        }

                    }
                }
            }
        }

        private void cmd_Server_CIPL_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCIPL_DIR = "", sCIPL_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCIPL_DIR = dr_1["CIPL_DIR"].ToString().Trim();
                    sCIPL_F_Name = dr_1["CIPL_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCIPL_DIR != "" && sCIPL_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCIPL_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCIPL_DIR + @"\" + sCIPL_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CP"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_Customs_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCustoms_DIR = "", sCustoms_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sCustoms_DIR = dr_1["CUSTOMS_DIR"].ToString().Trim();
                    sCustoms_F_Name = dr_1["CUSTOMS_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sCustoms_DIR != "" && sCustoms_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sCustoms_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sCustoms_DIR + @"\" + sCustoms_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "CU"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_Inbound_Doc_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sInbound_Doc_DIR = "", sInbound_Doc_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sInbound_Doc_DIR = dr_1["INBOUND_DOC_DIR"].ToString().Trim();
                    sInbound_Doc_F_Name = dr_1["INBOUND_DOC_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sInbound_Doc_DIR != "" && sInbound_Doc_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sInbound_Doc_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sInbound_Doc_DIR + @"\" + sInbound_Doc_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_Server_Inbound_Doc2_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sInbound_Doc2_DIR = "", sInbound_Doc2_F_Name = "";

            //=====
            if (txt_B_REF_No.Text.Trim() != "")
            {
                dr_1 = f_om_booking.get_Booking_1(txt_B_REF_No.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sInbound_Doc2_DIR = dr_1["INBOUND_DOC2_DIR"].ToString().Trim();
                    sInbound_Doc2_F_Name = dr_1["INBOUND_DOC2_F_NAME"].ToString().Trim();
                }
                dr_1.Close();
            }

            //=====
            if (sInbound_Doc2_DIR != "" && sInbound_Doc2_F_Name != "")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete File...? \n " + sInbound_Doc2_F_Name, "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
                else
                {
                    //=====                
                    if (File.Exists(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name) == true)
                    {
                        File.Delete(sDocument_Path + sInbound_Doc2_DIR + @"\" + sInbound_Doc2_F_Name); Application.DoEvents();
                    }

                    sResult = f_om_booking.delete_CIPL_Customs_IMG(txt_B_REF_No.Text.Trim(), "INBOUND_DOC2"); Application.DoEvents();

                    //=====
                    cmd_Search_Click(null, null);
                }
            }
        }

        private void cmd_List_Click(object sender, EventArgs e)
        {
            listView1.View = View.Details;

            Server_listView_CIPL.View = View.List;
            Server_listView_Customs.View = View.List;
            Server_listView_Inbound_Doc.View = View.List;
            Server_listView_Inbound_Doc2.View = View.List;           
        }

        private void cmd_Icon_Click(object sender, EventArgs e)
        {
            listView1.View = View.LargeIcon;

            Server_listView_CIPL.View = View.LargeIcon;
            Server_listView_Customs.View = View.LargeIcon;
            Server_listView_Inbound_Doc.View = View.LargeIcon;
            Server_listView_Inbound_Doc2.View = View.LargeIcon;           
        }

        private void pop_Shipper_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Shipper_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Shipper_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Shipper_ID.Text == "")
            {
                txt_Shipper_Name.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Shipper_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Shipper_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString().Trim();                
                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("Shipper Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Shipper_ID.Text = "";
                txt_Shipper_Name.Text = "";
                //pop_UP.Focus();
            }
            dt_1.Dispose();
        }

        private void popupContainerEdit1_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer("CODE", "SHIPPER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHIPPER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Shipper_ID.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Shipper_ID.Text.Trim();
            }          
        }

        private void listView1_ColumnClick(object sender, ColumnClickEventArgs e)
        {
            //using ListViewColumSortDLL; 
            //참조 추가 Service References 폴더 : ListViewColumSortDLL.dll

            //if (e.Column == 0)
            //{ // 0번 칼럼: 숫자 정렬

            //    ItemSort.sort(listView1, e, true);
            //}
            //else if (e.Column == 1)
            //{ // 1번 칼럼: 문자 정렬
            //    ItemSort.sort(listView1, e, false);
            //}
            //else
            //{ // 그 외 칼럼: 문자 정렬
            //    ItemSort.sort(listView1, e, false);
            //}

            ItemSort.sort(listView1, e, false);
        }

        private void txt_Bring_Seq_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (txt_Bring_Seq.Text == "")
                {
                    txt_Bring_TEL.Focus();
                    return;
                }

                //=====
                dt_1 = f_co_cust_3.get_Full_CUST3(pop_Cust_ID.Text.Trim(), txt_Bring_Seq.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Bring_TEL.Text = dt_1.Rows[0]["PIC_TEL"].ToString().Trim();
                    txt_Bring_PIC.Text = dt_1.Rows[0]["PIC_NAME"].ToString().Trim();
                    txt_Bring_Addr.Text = dt_1.Rows[0]["PICKUP_PLACE"].ToString().Trim();
                    txt_Bring_TEL.Focus();
                }
                else
                {
                    XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    //txt_Place_Seq.Focus();
                }
                dt_1.Dispose();
            }
        }

        // ## 소켓통신 start
        private void btn_push_Click(object sender, EventArgs e)
        {
            ConnectToServer();
            SendMessage();
        }


        private async void ConnectToServer()
        {
            tcpClient = new TcpClient();

            try
            {
                tcpClient.Connect("203.242.219.180", 8686); // 203.242.219.180 127.0.0.1
                //Console.WriteLine("Connected to server.");

                //  await ReceiveMessages();


            }
            catch (Exception ex)
            {
                Console.WriteLine("Error connecting to server: " + ex.Message);
            }
        }
        private async Task ReceiveMessages()
        {
            try
            {
                //Console.WriteLine("Common.comVarUserDEPT = " + Common.comVarUserDEPT);
                if (Common.comVarUserDEPT != "71")
                {
                    return;
                }
                NetworkStream serverStream = tcpClient.GetStream();
                byte[] message = new byte[4096];
                int bytesRead;

                while (true)
                {
                    bytesRead = serverStream.Read(message, 0, 4096);

                    if (bytesRead == 0)
                        break;

                    string serverMessage = Encoding.UTF8.GetString(message, 0, bytesRead);

                    // UI 업데이트를 Invoke를 사용하여 UI 스레드에서 수행
                    this.Invoke((MethodInvoker)delegate
                    {
                        //Console.WriteLine("Received from server: " + serverMessage);
                    });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error receiving message from server: " + ex.Message);
            }
        }


        private void SendMessage()
        {
            if (txt_B_REF_No.Text.ToString().Trim() == "")
            {
                return;
            }
            string sResult = "";
            if (tcpClient == null || !tcpClient.Connected)
            {
                Console.WriteLine("Not connected to server.");
                return;
            }

            try
            {
                NetworkStream clientStream = tcpClient.GetStream();
                byte[] message = Encoding.UTF8.GetBytes("PUSH:" + Common.comVarUserID + ":SI:" + txt_B_REF_No.Text.ToString().Trim());
                clientStream.Write(message, 0, message.Length);
                sResult = f_om_sales_sop.PushADD("PUSH:" + Common.comVarUserID + ":SI:" + txt_B_REF_No.Text.ToString().Trim());
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error sending message to server: " + ex.Message);
            }
        }

        private void frmClient_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (tcpClient != null && tcpClient.Connected)
                tcpClient.Close();
        }


        // ## 소켓통신 end
    }
}