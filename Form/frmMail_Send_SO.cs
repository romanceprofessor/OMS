using System;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraSplashScreen;
using DevExpress.XtraEditors;

using System.Data;

using F_LOGIS_CODE.CommonA;

using OMS.SQL;
using System.Collections;

namespace OMS.Form
{
    public partial class frmMail_Send_SO : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmBookingInput_SO _frmBookingInput_SO = null;

        public frmMail_Send_SO(frmBookingInput_SO _frm)
        {
            //=====
            InitializeComponent();

            //=====
            _frmBookingInput_SO = _frm;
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

            //=====
            Cursor.Current = Cursors.WaitCursor;
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

            //=====
            foreach (string sItem in lst_Receiver.Items)
            {
                iPos = sItem.ToString().IndexOf("]");
                sMail_Addr = sItem.ToString().Substring(iPos + 1).Trim();

                if (sMail_Addr != "")
                    sMail_Send_Result = mail_Send(sMail_Addr);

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
                    sMail_Send_Result = mail_Send(sMail_Addr);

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
                if (lbl_Mail_Type.Text == "Mail_1")
                    sMail_DB_Result = f_om_job_check.update_Job_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text, "Mail_1");

                if (lbl_Mail_Type.Text == "Mail_2")
                    sMail_DB_Result = f_om_job_check.update_Job_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text, "Mail_2");

                if (lbl_Mail_Type.Text == "Mail_3")
                    sMail_DB_Result = f_om_job_check.update_Job_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text, "Mail_3");

                _frmBookingInput_SO.display_Job_Process_Check(lbl_B_REF_No.Text, lbl_CUST_ID.Text);
                _frmBookingInput_SO.cmd_DB_Sync.Visible = false;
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
            string sMail_Contents_1 = "", sMail_Contents_2 = "";
            
            //===== Mail 보내기

            sMail_Greeting_1 = "수신 : 수신자 제위";
            sMail_Greeting_2 = "발신 : 포맨해운항공 / " + Common.comVarUser_K_Name;
            sMail_Greeting_3 = "안녕하십니까 ?  포맨해운항공 입니다.";
            sMail_Greeting_4 = "아래와 같이 화물 정보를 드리오니 업무에 참고하여 주시기 바랍니다.";

            if (mom_Contents.Text.Trim().Length >= 57)
            {
                sMail_Contents_1 = mom_Contents.Text.Trim().Substring(0, 57);
                sMail_Contents_2 = mom_Contents.Text.Trim().Substring(57);
            }
            else
            {
                sMail_Contents_1 = mom_Contents.Text.Trim();
            }

            //=====
            sMail_Send_Result = CommonA.Mail.Mail_Send_Form("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS", txt_Subject.Text.Trim(),
                                                            sArg_Mail_Receiver, sMail_CC, sMail_Greeting_1,
                                                            sMail_Greeting_2, sMail_Greeting_3, sMail_Greeting_4,
                                                            lbl_Vessel_FLT.Text, lbl_ATD_ATA.Text.Trim(), txt_ATD_ATA.Text.Trim(),
                                                            lbl_MH_BL_NO.Text.Trim(), txt_Mail_Guide.Text.Trim(), txt_HBL_No.Text.Trim(), txt_VESSEL_FLTNo.Text.Trim(), txt_POL.Text.Trim(),
                                                            txt_POD.Text.Trim(), txt_Cargo_Detail.Text.Trim(),
                                                            txt_Mail_Guide_1.Text.Trim(), sMail_Contents_1, sMail_Contents_2);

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
    }
}