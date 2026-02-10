using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using F_LOGIS_CODE.CommonA;

using OMS.SQL;
using System.Collections;

namespace OMS.Form
{
    public partial class frmMail_Booking_Send_AO : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_AO _frmBookingInput_AO = null;

        public frmMail_Booking_Send_AO(frmBookingInput_AO _frm)
        {
            InitializeComponent();
            //=====
            _frmBookingInput_AO = _frm;
        }
       
        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Mail_Send_Click(object sender, EventArgs e)
        {
            //=====
            int iPos;
            string sMail_Addr;
            string sMail_Send_Result = "";
            string sMail_Send_Result_Flag = "OK";
            string sMail_DB_Result = "";
            string sShip_Type = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

            sShip_Type = lbl_Ship_Type.Text.Trim();
            //=====
            foreach (string sItem in lst_Receiver.Items)
            {
                iPos = sItem.ToString().IndexOf("]");
                sMail_Addr = sItem.ToString().Substring(iPos + 1).Trim();

                if (sMail_Addr != "")
                {
                    switch (sShip_Type)
                    {
                        case "S" : sMail_Send_Result = mail_Send(sMail_Addr); break;
                        case "A": sMail_Send_Result = mail_Send_Air(sMail_Addr); break;
                    }
                }
                    

                if (sMail_Send_Result == "OK")
                    lst_Mail_Result.Items.Add(sMail_Addr + " -> " + "Send OK");
                else
                {
                    lst_Mail_Result.Items.Add(sMail_Addr + " -> " + "Not Send");
                    sMail_Send_Result_Flag = "FAIL";
                }
            }

            foreach (string sItem in lst_CC.Items)
            {
                iPos = sItem.ToString().IndexOf("]");
                sMail_Addr = sItem.ToString().Substring(iPos + 1).Trim();

                if (sMail_Addr != "")
                {
                    switch (sShip_Type)
                    {
                        case "S": sMail_Send_Result = mail_Send(sMail_Addr); break;
                        case "A": sMail_Send_Result = mail_Send_Air(sMail_Addr); break;
                    }
                }

                if (sMail_Send_Result == "OK")
                    lst_Mail_Result.Items.Add(sMail_Addr + " -> " + "Send OK");
                else
                {
                    lst_Mail_Result.Items.Add(sMail_Addr + " -> " + "Not Send");
                    sMail_Send_Result_Flag = "FAIL";
                }
            }

            Application.DoEvents();

            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;
            Application.DoEvents();

            pnl_Mail_Send.Location = new Point(155, 130);
            pnl_Mail_Send.Visible = true;

            //foreach (string sItem in lst_Receiver.Items)
            //{
            //    iPos = sItem.ToString().IndexOf("]");
            //    sMail_Addr = sItem.ToString().Substring(iPos + 1).Trim();

            //    if (sMail_Receiver == "")
            //        sMail_Receiver = sMail_Addr;
            //    else
            //        sMail_Receiver = sMail_Receiver + ", " + sMail_Addr;
            //}

            //foreach (string sItem in lst_CC.Items)
            //{
            //    iPos = sItem.ToString().IndexOf("]");
            //    sMail_Addr = sItem.ToString().Substring(iPos + 1).Trim();

            //    if (sMail_CC == "")
            //        sMail_CC = sMail_Addr;
            //    else
            //        sMail_CC = sMail_CC + ", " + sMail_Addr;
            //}

            //sMail_Vessel_FLT_Tile = lbl_Vessel_FLT.Text;
            
            ////===== Mail 보내기
            //if (sMail_Receiver != "")
            //{
            //    //===== Mail Greeting
            //    sMail_Greeting_1 = "수신 : 수신자 제위";
            //    sMail_Greeting_2 = "안녕하십니까 ?  포맨해운항공 입니다.";
            //    sMail_Greeting_3 = "아래와 같이 화물 정보를 드리오니 업무에 참고하여 주시기 바랍니다.";

            //    if (mom_Contents.Text.Trim().Length >= 57)
            //    {
            //        sMail_Contents_1 = mom_Contents.Text.Trim().Substring(0, 57);
            //        sMail_Contents_2 = mom_Contents.Text.Trim().Substring(57);
            //    }
            //    else
            //    {
            //        sMail_Contents_1 = mom_Contents.Text.Trim();
            //    }

            //    //=====
            //    sMail_Send_Result = CommonA.Mail.Mail_Send_Form("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS", txt_Subject.Text.Trim(),
            //                                                    sMail_Receiver, sMail_CC, sMail_Greeting_1,
            //                                                    sMail_Greeting_2, sMail_Greeting_3,
            //                                                    sMail_Vessel_FLT_Tile, lbl_ATD_ATA.Text.Trim(), txt_ATD_ATA.Text.Trim(),
            //                                                    txt_Mail_Guide.Text.Trim(), txt_HBL_No.Text.Trim(), txt_VESSEL_FLTNo.Text.Trim(), txt_POL.Text.Trim(),
            //                                                    txt_POD.Text.Trim(), txt_Cargo_Detail.Text.Trim(),
            //                                                    txt_Mail_Guide_1.Text.Trim(), sMail_Contents_1, sMail_Contents_2);

            //    Application.DoEvents();
            //    //=====
            if (sMail_Send_Result_Flag == "OK")
            {
                //=====
                if (lbl_Mail_Type.Text == "Mail_0")
                    sMail_DB_Result = f_om_job_check.update_Job_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text, "Mail_0");

                _frmBookingInput_AO.display_Job_Process_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text);
                _frmBookingInput_AO.cmd_DB_Sync.Visible = false;
            }

            //}

            //=====
            
            //this.Close();
        }

        private string mail_Send(string sArg_Mail_Receiver)
        {
            //=====
            string sMail_CC = "";
            string sMail_Send_Result;
            string sMail_Greeting_1 = "", sMail_Greeting_2 = "", sMail_Greeting_3 = "", sMail_Greeting_4 = "";
            
            //===== Mail 보내기

            sMail_Greeting_1 = "수신 : 수신자 제위";
            sMail_Greeting_2 = "발신 : 포맨해운항공 / " + Common.comVarUser_K_Name;
            sMail_Greeting_3 = "안녕하십니까 ?  포맨해운항공 입니다.";
            sMail_Greeting_4 = "아래와 같이 화물 정보를 드리오니 업무에 참고하여 주시기 바랍니다.";

            //=====
            sMail_Send_Result = CommonA.Mail.Mail_Send_Form_Booking("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS", txt_Subject.Text.Trim(),
                                                                    sArg_Mail_Receiver, sMail_CC, sMail_Greeting_1,
                                                                    sMail_Greeting_2, sMail_Greeting_3, sMail_Greeting_4,
                                                                    txt_SHIPPER.Text.Trim(), txt_PIC.Text.Trim(),
                                                                    txt_POL_POD.Text.Trim(), null, txt_LINE.Text.Trim(), txt_VESSEL_NAME.Text.Trim(),
                                                                    txt_SIZE_QTY.Text.Trim(), txt_DOC.Text.Trim(), txt_ETD.Text.Trim(), txt_ETA.Text.Trim(), txt_Custom_1.Text.Trim(), 
                                                                    txt_CARGO.Text.Trim(), txt_BOOKING_NO.Text.Trim(), txt_DATE.Text.Trim(),
                                                                    txt_UP_PLACE.Text.Trim(), txt_Up_Addr.Text.Trim(), txt_Custom_3.Text.Trim(), txt_Custom_2.Text.Trim(), txt_Pick.Text.Trim(), txt_Custom_4.Text.Trim());

            Application.DoEvents();

            return sMail_Send_Result;
                
        }

        private string mail_Send_Air(string sArg_Mail_Receiver)
        {
            //=====
            string sMail_CC = "";
            string sMail_Send_Result;
            string sMail_Greeting_1 = "", sMail_Greeting_2 = "", sMail_Greeting_3 = "", sMail_Greeting_4 = "";

            //===== Mail 보내기

            sMail_Greeting_1 = "수신 : 수신자 제위";
            sMail_Greeting_2 = "발신 : 포맨해운항공 / " + Common.comVarUser_K_Name;
            sMail_Greeting_3 = "안녕하세요.";
            sMail_Greeting_4 = "항공 스케줄 보내 드리오니 확인 부탁 드립니다.";

            //=====
            sMail_Send_Result = CommonA.Mail.Mail_Send_Form_Booking_Air("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS", txt_Subject.Text.Trim(),
                                                                    sArg_Mail_Receiver, sMail_CC, sMail_Greeting_1,
                                                                    sMail_Greeting_2, sMail_Greeting_3, sMail_Greeting_4,
                                                                    txt_SHIPPER.Text.Trim(), txt_PIC.Text.Trim(),
                                                                    txt_POL_POD.Text.Trim(), txt_LINE.Text.Trim(), txt_VESSEL_NAME.Text.Trim(),
                                                                    txt_SIZE_QTY.Text.Trim(), txt_DOC.Text.Trim(), txt_CARGO.Text.Trim(),
                                                                    txt_ETA.Text.Trim(), txt_BOOKING_NO.Text.Trim(), txt_Custom_1.Text.Trim(), 
                                                                    txt_DATE.Text.Trim(), txt_UP_PLACE.Text.Trim(), txt_Up_Addr.Text.Trim(),
                                                                    txt_Pick.Text.Trim(), txt_Custom_2.Text.Trim(), txt_Custom_3.Text.Trim(),
                                                                    txt_Custom_4.Text.Trim(), txt_Custom_5.Text.Trim());

            Application.DoEvents();

            return sMail_Send_Result;

        }

        private void cmd_Receiver_R_Click(object sender, EventArgs e)
        {
            //=====
            if (lst_Receiver.Text.Trim() != "")
            {
                //lst_Receiver.Items.RemoveAt(lst_Receiver.SelectedIndex);               
                ArrayList temp = new ArrayList();
                foreach (int index in lst_Receiver.SelectedIndices)
                    temp.Add(index);               
                for (int i = temp.Count - 1; i >= 0; i--)
                    lst_Receiver.Items.RemoveAt((int)temp[i]);                  
            }
        }

        private void cmd_CC_R_Click(object sender, EventArgs e)
        {
            //=====
            if (lst_CC.Text.Trim() != "")
            {
                //lst_CC.Items.RemoveAt(lst_CC.SelectedIndex);
                ArrayList temp = new ArrayList();
                foreach (int index in lst_CC.SelectedIndices)
                    temp.Add(index);
                for (int i = temp.Count - 1; i >= 0; i--)
                    lst_CC.Items.RemoveAt((int)temp[i]);                  
            }
        }

        private void cmd_Receiver_A_Click(object sender, EventArgs e)
        {
            //=====
            int iPos;

            iPos = txt_Receiver_A.Text.Trim().IndexOf("@");
            if (iPos > 0)
                lst_Receiver.Items.Add("[ADD] " + txt_Receiver_A.Text.Trim());
        }

        private void cmd_CC_A_Click(object sender, EventArgs e)
        {
            //=====
            int iPos;

            iPos = txt_CC_A.Text.Trim().IndexOf("@");
            if (iPos > 0)
                lst_CC.Items.Add("[ADD] " + txt_CC_A.Text.Trim());
        }

        private void lab_Custom_3_Click(object sender, EventArgs e)
        {

        }
    }
}