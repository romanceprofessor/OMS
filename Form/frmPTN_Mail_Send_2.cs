using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Diagnostics;

using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.Form;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using System.Runtime.InteropServices;
using System.IO;
using System.Text;
using System.Net.Mail;
using System.Drawing;
using System.Net.Mime;
using System.Net;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using System.Globalization;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OMS.Form
{
    public partial class frmPTN_Mail_Send_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        Point PanelMouseDownLocation;       

        //=====
        DataTable _tbl_STOP = new DataTable();
        DataTable _tbl_PTN  = new DataTable();
        DataTable dt_POPUP  = new DataTable();
        

        //===== Group Mail
        DataTable _tbl_Group_Mail = new DataTable();
        DataTable _tbl_Group_Mail_Address = new DataTable();

        //===== Mail Form
        DataTable _tbl_Mail_Form = new DataTable();
        DataTable _tbl_Mail_Form_Save = new DataTable();

        //=====
        string[] OrderFieldName = null;
        string[] OrderFieldName_AIR_Rate = null;

        string DefaultType = "1";


        public frmPTN_Mail_Send_2()
        {
            //=====
            InitializeComponent();


            CreateTable_Mail_STOP();
            CreateTable_Group_Mail();
            CreateTable_Group_Mail_Address();
            CreateTable_Mail_Form();
            CreateTable_Mail_Form_Save();
            cmd_Loss_Rate_ALL_Apply_Click();

            //===== 필드 Order 초기화
            OrderFieldName = new string[7];

            OrderFieldName[0] = "frt_name";
            OrderFieldName[1] = "20ft";
            OrderFieldName[2] = "40ft";
            OrderFieldName[3] = "40hq";
            OrderFieldName[4] = "sur_charge";
            OrderFieldName[5] = "free_time";
            OrderFieldName[6] = "validity";

            OrderFieldName_AIR_Rate = new string[12];
            OrderFieldName_AIR_Rate[0] = "frt_name";
            OrderFieldName_AIR_Rate[1] = "min";
            OrderFieldName_AIR_Rate[2] = "n";
            OrderFieldName_AIR_Rate[3] = "45";
            OrderFieldName_AIR_Rate[4] = "100";
            OrderFieldName_AIR_Rate[5] = "300";
            OrderFieldName_AIR_Rate[6] = "500";
            OrderFieldName_AIR_Rate[7] = "1000";
            OrderFieldName_AIR_Rate[8] = "fsc";
            OrderFieldName_AIR_Rate[9] = "other";
            OrderFieldName_AIR_Rate[10] = "routing";
            OrderFieldName_AIR_Rate[11] = "validity";


            if (Common.comVarUserDEPT == "영업팀")
            {
                DefaultType = "2";
                labelControl31.Visible = false;
                txt_MailFrom.Visible   = false;
                labelControl32.Visible = false;
                txt_EngName.Visible    = false;
                cmd_Image_File.Enabled = false;
                label_count.Visible    = true;
                txt_count.Visible      = true;
            }
            else
            {
                DefaultType = "1";
            }

            SelectStopMail();
               
        }


        private void CreateTable_Group_Mail()
        {
            //=====
            _tbl_Group_Mail.Columns.Add("select", typeof(bool));
            _tbl_Group_Mail.Columns.Add("w_id", typeof(string));
            _tbl_Group_Mail.Columns.Add("group_mail_id", typeof(string));
            _tbl_Group_Mail.Columns.Add("group_mail_name", typeof(string));          
        }

        private void CreateTable_Group_Mail_Address()
        {
            //=====
            _tbl_Group_Mail_Address.Columns.Add("seq", typeof(int));
            _tbl_Group_Mail_Address.Columns.Add("ptn_name", typeof(string));
            _tbl_Group_Mail_Address.Columns.Add("grRep", typeof(string));     
            _tbl_Group_Mail_Address.Columns.Add("pic", typeof(string));
            _tbl_Group_Mail_Address.Columns.Add("email", typeof(string));
        }

        private void CreateTable_Mail_Form()
        {
            //=====
            _tbl_Mail_Form.Columns.Add("seq", typeof(string));
            _tbl_Mail_Form.Columns.Add("mail_memo", typeof(string));
            _tbl_Mail_Form.Columns.Add("mail_seq", typeof(string));
            _tbl_Mail_Form.Columns.Add("w_id", typeof(string));           

        }

        private void CreateTable_Mail_Form_Save()
        {
            //=====
            _tbl_Mail_Form_Save.Columns.Add("seq", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("mail_memo", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("mail_seq", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("w_id", typeof(string));

        }

        private void CreateTable_Mail_STOP()
        {
            //=====
            _tbl_STOP.Columns.Add("stop_seq", typeof(string));
            _tbl_STOP.Columns.Add("stop_ptn_name", typeof(string));
            _tbl_STOP.Columns.Add("stop_email", typeof(string));
            _tbl_STOP.Columns.Add("stop_memo", typeof(string));
         
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void frmPTN_Mail_Send_Load(object sender, EventArgs e)
        {
            //=====
            tab_Main.SelectedTabPage = tab_Rate;

            //===== 초기값 발송자 이메일 주소 설정
            txt_MailFrom.Text = Common.comVarUserEMail;

            //===== 초기값 발송자 영문 이름 설정
            txt_EngName.Text = Common.comVarUser_E_Name;                

            //===== Outlook 서명 가져오기
            ReadSignatureCombo();


            //===== 조회 리스트 표시
            //cmd_Search_Click(null, null);

        }

   
        private void cmd_Loss_Rate_ALL_Apply_Click()
        {
            //=====
            string sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sDest_Code; 
            string sW_ID, sGroup_Mail_ID, sGroup_Mail_Name;
            string sPoint_Price = "", sPoint_Trans = "", sPoint_Response = "", sPoint_Account = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_PTN.Clear(); 

            //=====
            SqlDataReader dr_1 = null;

            //=====
            DataRow[] dRow;

            DataTable dt_PTN_Main_Rating = null;

            dt_PTN_Main_Rating = f_om_ptn_mail_rating.get_PTN_Mail_Rating();

        //    dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(pop_Nation_ID.Text, pop_Nation_ID2.Text, pop_Nation_ID3.Text, pop_Nation_ID4.Text);
        //    if (dr_1.HasRows)
        //    {
        //        while (dr_1.Read())
        //        {
        //            //=====
        //            sNation_ID = dr_1["NATION_ID"].ToString().Trim();
        //            sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
        //            sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();
        //            sPIC = dr_1["PIC"].ToString().Trim();
        //            sEMail = dr_1["EMAIL"].ToString().Trim();
        //            sDest_Code = dr_1["DEST_CODE"].ToString().Trim();
        //
        //            sWCA = dr_1["CHECK_WCA"].ToString().Trim();
        //            sWPA = dr_1["CHECK_WPA"].ToString().Trim();
        //            sCQR = dr_1["CHECK_CQR"].ToString().Trim();
        //            sPFI = dr_1["CHECK_PFI"].ToString().Trim();
        //            sAA = dr_1["CHECK_AA"].ToString().Trim();
        //            sPPL = dr_1["CHECK_PPL"].ToString().Trim();
        //            sCLN = dr_1["CHECK_CLN"].ToString().Trim();
        //            sJCNET = dr_1["CHECK_JCNET"].ToString().Trim();
        //
        //            if (sWCA != "Y" && sWPA != "Y" && sCQR != "Y" && sPFI != "Y" && sAA != "Y" && sPPL != "Y" && sCLN != "Y" && sJCNET != "Y")
        //                sNone = "Y";
        //            else
        //                sNone = "";
        //
        //            sNot_Used = dr_1["NOT_USED"].ToString().Trim();
        //            sNot_Send = dr_1["NOT_SEND"].ToString().Trim();
        //
        //            sPoint_Price = "";
        //            sPoint_Trans = "";
        //            sPoint_Response = "";
        //            sPoint_Account = "";
        //
        //            //===== 파트너 평가 Table 에서 평가정보가 존재하는지 확인
        //            dRow = dt_PTN_Main_Rating.Select("PTN_NAME = " + "'" + sPTN_Name + "' " + " AND " + "NATION_ID = " + "'" + sNation_ID + "' " + " AND " + "DEST_CODE = " + "'" + sDest_Code + "' ");
        //            foreach (DataRow row in dRow)
        //            {
        //                sPoint_Price = row["POINT_PRICE"].ToString().Trim();
        //                sPoint_Trans = row["POINT_TRANS"].ToString().Trim();
        //                sPoint_Response = row["POINT_RESPONSE"].ToString().Trim();
        //                sPoint_Account = row["POINT_ACCOUNT"].ToString().Trim();
        //            }
        //            Array.Clear(dRow, 0, dRow.Length);
        //
        //            //=====
        //            main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sDest_Code, sPIC, sEMail, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sPoint_Price, sPoint_Trans, sPoint_Response, sPoint_Account);
        //        }
        //    }
        //    dr_1.Close();
        //    grd_List_Select.DataSource = _tbl_PTN;
        //    grd_List_Select_View.RefreshData();
        //    grd_List_Select.RefreshDataSource();
        //    grd_List_Select_View.FocusedRowHandle = 0;
        //
        //    //===== Group Mail 가져오기
        //    _tbl_Group_Mail.Clear(); 
        //    Application.DoEvents(); 
        //    grd_List_Group.DataSource = null;
        //    Application.DoEvents();

            dr_1 = f_om_ptn_mail_group.get_PTN_Mail_Group_Body2(Common.comVarUserID);         
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sW_ID            = dr_1["W_ID"].ToString().Trim();
                    sGroup_Mail_ID   = dr_1["GROUP_MAIL_ID"].ToString().Trim();
                    sGroup_Mail_Name = dr_1["GROUP_MAIL_NAME"].ToString().Trim();                           

                    //=====
                    Group_Mail_Display_DataSet(sW_ID, sGroup_Mail_ID, sGroup_Mail_Name);
                }
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void SelectStopMail()
        {
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            DataRow dt_row     = null;
            SqlDataReader dr_1 = null;

            _tbl_STOP.Clear();

            dr_1 = f_om_ptn_mail_group.get_PTN_Mail_Group_Body_STOP();
            if (dr_1.HasRows)
            {
                int stopCnt = 1;
                while (dr_1.Read())
                {
                    dt_row = _tbl_STOP.NewRow();
                    dt_row["stop_seq"]      = stopCnt.ToString();
                    dt_row["stop_ptn_name"] = dr_1["ptn_name"].ToString().Trim();
                    dt_row["stop_email"]    = dr_1["email"].ToString().Trim();
                    dt_row["stop_memo"]     = dr_1["memo"].ToString().Trim();
                    _tbl_STOP.Rows.Add(dt_row);
                    stopCnt++;
                }
            }
            dr_1.Close();

            grd_List_Stop_Mail.DataSource = _tbl_STOP;
            grd_List_Stop_Mail_Viewer.RefreshData();
            grd_List_Stop_Mail.RefreshDataSource();
            Cursor.Current = Cursors.Default; Application.DoEvents();
            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void Group_Mail_Display_DataSet(string sArg_W_ID, string sArg_Group_Mail_ID, string sArg_Group_Mail_Name)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Group_Mail.NewRow();
            dt_row["select"] = false;
            dt_row["w_id"] = sArg_W_ID;
            dt_row["group_mail_id"] = sArg_Group_Mail_ID;
            dt_row["group_mail_name"] = sArg_Group_Mail_Name;                       

            _tbl_Group_Mail.Rows.Add(dt_row);
        }

        private void cmd_Mail_Text_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject.Text = ""; mem_Body.Text = ""; mem_End.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_body.get_Mail_Body(DefaultType);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject.Text = dr_1["SUBJECT"].ToString().Trim().Replace("'", "''");
                mem_Body.Text    = dr_1["G_BODY"].ToString().Trim().Replace("'", "''");
                mem_End.Text     = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Mail_Text_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sResult = f_om_mail_body.delete_PTN_Mail_Body();

            //=====
            sResult = f_om_mail_body.save_Mail_Body(txt_Subject.Text.Trim().Replace("'", "''"), mem_Body.Text.Trim().Replace("'", "''"), mem_End.Text.Trim());

            //=====
            cmd_Mail_Text_Search_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

       
        //===== 아웃룩 서명 가져오기
        private void ReadSignatureCombo()
        {
            string appDataDir = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\\Microsoft\\Signatures";
            string signature = string.Empty;            
            string sWindowsID = "";           
           
            DirectoryInfo diInfo = new DirectoryInfo(appDataDir);

          // if (diInfo.Exists)
          // {
          //     FileInfo[] fiSignature = diInfo.GetFiles("*.htm");              
          //     //===== 서명 이름 찾기
          //     if (fiSignature.Length > 0)
          //     {
          //         for (int i = 0; i < fiSignature.Length; i++)
          //         {
          //             sWindowsID = fiSignature[i].Name.Replace(".htm", "");
          //             cbo_Signature.Properties.Items.Add(sWindowsID.ToString().Trim());
          //         }
          //         cbo_Signature.Text = fiSignature[0].Name.Replace(".htm", "");
          //
          //     }
          //     else
          //     {
          //         chk_Signature.Checked = false;
          //     }
          // }
            
        }

        private string ReadSignature(string Arg_ID)
        {
            string appDataDir = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\\Microsoft\\Signatures";
            string signature = string.Empty;
            string sWindowsID = "";
            int iSelectSignature = 0;

            DirectoryInfo diInfo = new DirectoryInfo(appDataDir);

            if (diInfo.Exists)
            {
                FileInfo[] fiSignature = diInfo.GetFiles("*.htm");

                //===== 선택된 ID 찾기
                for (int i = 0; i < fiSignature.Length; i++)
                {
                    sWindowsID = fiSignature[i].Name.Replace(".htm", "");
                    if (Arg_ID == sWindowsID)
                        iSelectSignature = i;                    
                }
                               
                //===== 서명 이름 찾기
                //sWindowsID = fiSignature[0].Name.Replace(".htm", "");


                if (fiSignature.Length > 0)
                {
                    StreamReader sr = new StreamReader(fiSignature[iSelectSignature].FullName, Encoding.Default);
                    signature = sr.ReadToEnd();

                    if (!string.IsNullOrEmpty(signature))
                    {
                        string fileName = fiSignature[iSelectSignature].Name.Replace(fiSignature[iSelectSignature].Extension, string.Empty);
                        signature = signature.Replace(fileName + "_files/", appDataDir + "/" + fileName + "_files/").Replace("src=\"" + Arg_ID + ".files/image001.gif\"", "src=\"http://fmols.co.kr/images/FormanMembership.gif\"");
                    }
                }
            }
            return signature;
        }       

        private void display_Mail_Form_Pannel()
        {            
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form.Clear(); Application.DoEvents();
            grd_List_Mail_Form.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            if(chk_All_Data.Checked == true)
                dr_1 = f_om_mail_body.get_Mail_Body_All(DefaultType);
            else
                dr_1 = f_om_mail_body.get_Mail_Body(DefaultType);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq  = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID      = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form.DataSource = _tbl_Mail_Form;
            grd_List_Mail_Form_View.RefreshData();
            grd_List_Mail_Form.RefreshDataSource();
            grd_List_Mail_Form_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();


            pnl_Mail_Form_Search.Location = new Point(440, 131);
            pnl_Mail_Form_Search.Visible = true;
        }

        private void Mail_Form_Display_DataSet(string sArg_SEQ, string sMail_Memo, string sMail_Seq, string sArg_W_ID)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Form.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["mail_memo"] = sMail_Memo;
            dt_row["mail_seq"] = sMail_Seq;
            dt_row["w_id"] = sArg_W_ID;
           
            _tbl_Mail_Form.Rows.Add(dt_row);
        }


        private void display_Body_Message(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject.Text = ""; mem_Body.Text = ""; mem_End.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_body.get_Mail_Body_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject.Text = dr_1["SUBJECT"].ToString().Trim().Replace("'", "''");
                mem_Body.Text = dr_1["G_BODY"].ToString().Trim().Replace("'", "''");
                mem_End.Text = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

  


       

      
       
        private void cmd_Mail_Send_Click(object sender, EventArgs e)
        {
            string sOutlook_Body = "";
            string sfrt_name = "", s20ft = "", s40ft = "", s40hq = "", ssur_charge = "", sfree_time = "", svalidity = "";
            string sAfrt_name = "", sAmin = "", sAn = "", sA45 = "", sA100 = "", sA300 = "", sA500 = "", sA1000 = "", sAfsc = "", sAother = "", sArouting = "", sAvalidity = "";
            bool bCheck = false;

            int iMailAddressTotalCount = 0;
            int iMailAddressCount = 0;           

            string sPartnerName = "";
            string sPIC = "";
            string sMailAddress = "";
            string sCcAddresses = "";
            string sMail_Send_Result = "";
            string sResult;
            string sGroup_Mail_ID;
            string sMailSend_SN, sNew_MailSend_SN;
            string sTemp_No;
            int iTemp_No;
            string sNot_Used = "N";
            string sNot_Send = "N";

            SqlDataReader dr_1 = null, dr_2 = null, dr_3 = null, dr_4 = null;

         

            //===== 메일 그룹 선택 여부 체크
          //  for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
          //  {
          //      bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
          //      if (bCheck == true)
          //      {
          //          sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
          //          dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data_count(sGroup_Mail_ID, DefaultType);
          //          if (dr_1.HasRows)
          //          {
          //              dr_1.Read();
          //              iMailAddressCount = int.Parse(dr_1["sCount"].ToString());
          //          }
          //          dr_1.Close();
          //      }
          //  }

            if (txt_MailFrom.Text.Trim() == "")
            {
                XtraMessageBox.Show("EeMail Address is required ! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_MailFrom.Focus();

                return;
            }
            if (txt_EngName.Text.Trim() == "")
            {
                XtraMessageBox.Show("English Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_EngName.Focus();
                return;
            }

            if (iMailAddressCount == 0)
            {
                XtraMessageBox.Show("No email address selected... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            iMailAddressTotalCount = iMailAddressCount;
            txt_Total_Count.Text = "0/" + iMailAddressTotalCount.ToString();
           

            iMailAddressCount = 0;

            //===== 메일 전송 여부 확인
            DialogResult sYesNo = XtraMessageBox.Show("Do you want to send mail...?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;
        
            //==== 로그화면 활성화
            lst_Log.Items.Clear();
            int centerX = (this.ClientSize.Width - pnl_preview.Width) / 2;
            int centerY = (this.ClientSize.Height - pnl_preview.Height) / 2;

            panel_Log.Location = new Point(centerX, centerY);
            panel_Log.Visible = true;
    
            //======= Mail 전송 No 생성           
            sMailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd");
            dr_1 = f_om_mail_log.get_Mail_Log_SN(sMailSend_SN);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                //=====
                sTemp_No = dr_1["send_no"].ToString().Trim().Substring(dr_1["send_no"].ToString().Trim().Length - 3, 3);
                iTemp_No = int.Parse(sTemp_No) + 1;
                if (iTemp_No > 99)
                {
                    sTemp_No = iTemp_No.ToString();
                }
                else if (iTemp_No > 9)
                {
                    sTemp_No = "0" + iTemp_No.ToString();
                }
                else
                {
                    sTemp_No = "00" + iTemp_No.ToString();
                }

                sNew_MailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd") + sTemp_No;

            }
            else
            {
                sNew_MailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd") + "001";
            }
            dr_1.Close();


       


            lst_Log.Items.Add("..............................Mail Send Start.............................");
            lst_Log.Items.Add(" ");

            //====================================================================================================
            //====================================================================================================
            //===== 그룹 메일 발송 시작            
            //====================================================================================================
            //====================================================================================================
            string wName     = "";
            string wPosition = "";
            string wMail     = "";
            string wMobile   = "";
            string wTel      = "";
            
            string wREP      = "";

            SmtpClient smtp = new SmtpClient("MA35.mailplug.co.kr", 25);
            smtp.DeliveryMethod = SmtpDeliveryMethod.Network;


            dr_1 = f_co_user.get_USER(Common.comVarUserID);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                wName     = dr_1["user_ename"].ToString().Trim();
                wPosition = dr_1["position_id"].ToString().Trim();
                wMail     = dr_1["email"].ToString().Trim();
                wMobile   = dr_1["mobile"].ToString().Trim();
                wTel      = dr_1["tel"].ToString().Trim();
            }
            dr_1.Close();

            if (wPosition == "10") wPosition = "Director";
            else if (wPosition == "15") wPosition = "Director";
            else if (wPosition == "16") wPosition = "Deputy General Manager";
            else if (wPosition == "17") wPosition = "Manager";
            else if (wPosition == "18") wPosition = "Assistant Manager";
            else if (wPosition == "19") wPosition = "Senior Staff";
            else if (wPosition == "20") wPosition = "Staff";


          //  for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
          //{
          //    bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
          //    if (bCheck == true)
          //    {
          //        sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
          //        dr_1 = f_om_ptn_mail_body.get_PTN_Mail_GroupBy_PTNname(sGroup_Mail_ID, DefaultType);
          //        if (dr_1.HasRows)
          //        {
          //            while (dr_1.Read())
          //            {           
          //                sPartnerName = dr_1["ptn_name"].ToString().Trim();
          //
          //                dr_4 = f_om_ptn_mail_body.get_PTN_Mail_GroupBy_PTNname_DataCHK(sGroup_Mail_ID, sPartnerName, DefaultType);
          //                if (dr_4.HasRows)
          //                {
          //                    string sPicREP  = "";
          //                    string tempMail = "";
          //                    dr_3 = f_om_ptn_mail_body.get_PTN_Mail_GroupBy_PTNname_Data(sGroup_Mail_ID, sPartnerName, DefaultType);
          //                     if (dr_3.HasRows)
          //                     {
          //                         while (dr_3.Read())
          //                         {
          //                             wREP         = dr_3["check_rep"].ToString().Trim();
          //                             tempMail     = dr_3["email"].ToString().Trim();
          //                             sPIC         = dr_3["pic"].ToString().Trim();
          //                             sNot_Used    = dr_3["not_used"].ToString().Trim();
          //                             
          //                             if (sNot_Used != "Y")
          //                             {
          //                                 if (wREP == "Y")
          //                                 {
          //                                     if (sPicREP == "")
          //                                     {
          //                                         sPicREP = sPIC;
          //                                     }
          //                                     else
          //                                     {
          //                                         sPicREP = sPicREP + " & " + sPIC;
          //                                     }
          //
          //                                     if (sMailAddress == "")
          //                                     {
          //                                         sMailAddress = tempMail;
          //                                     }
          //                                     else
          //                                     {
          //                                         sMailAddress = sMailAddress + "," + tempMail;
          //                                     }
          //                                     
          //                                 }
          //                                 else
          //                                 {
          //                                     if (sCcAddresses == "")
          //                                     {
          //                                         sCcAddresses = tempMail;
          //                                     }
          //                                     else
          //                                     {
          //                                         sCcAddresses = sCcAddresses + "," + tempMail;
          //                                     }
          //                                    
          //                                 }
          //                             }
          //                             //===== 발송 메일 수량
          //                             iMailAddressCount++;
          //                         }//dr_3 while end
          //                     
          //                         //## 메일 내용 
          //                         sOutlook_Body = MailContent(wName, wPosition, wMail, wMobile, wTel, sPartnerName, sPicREP, "", txt_Image_File.Text.Trim());
          //
          //                         //===== 메일 발송 시작
          //                         if (sMailAddress!="")
          //                            // sMail_Send_Result = "Error";
          //                             sMail_Send_Result = Mail_Send_PTN_Reusable(smtp, txt_MailFrom.Text, txt_EngName.Text, sMailAddress, sCcAddresses, sOutlook_Body, txt_Subject.Text, txt_Attach_File.Text);
          //                         else
          //                             sMail_Send_Result = "Error";
          //
          //                         if (sMail_Send_Result == "OK")
          //                         {
          //                             lst_Log.Items.Add(sMailAddress + " : OK");
          //                         }
          //                         else
          //                         {
          //                             if (sMailAddress == "") sMailAddress = sPartnerName;
          //
          //                             if (sNot_Used == "Y")
          //                                 lst_Log.Items.Add(sMailAddress + " : 사용 중지 업체");
          //                             else if (sNot_Send == "Y")
          //                                 lst_Log.Items.Add(sMailAddress + " : Auto Mail 발송 금지");
          //                             else
          //                                 lst_Log.Items.Add(sMailAddress + " : Error");
          //                         }
          //
          //                      
          //
          //                         txt_Total_Count.Text = iMailAddressCount.ToString() + "/" + iMailAddressTotalCount.ToString();
          //
          //                         //===== 정상 메일인 경우에만 로그 저장
          //                         if (sMail_Send_Result == "OK")
          //                         {
          //                             string sSea_POL = "", sSea_POD = "", sAir_POL = "", sAir_POD = "";
          //                             string sAir_POL_Code = "", sAir_POD_Code = "", sSea_POL_Code = "", sSea_POD_Code = "";
          //                             //===== 메일 로그 저장   
          //                             sResult = f_om_mail_log.save_Mail_Port_Log(sNew_MailSend_SN, txt_Subject.Text, sAir_POL_Code, sAir_POL, sAir_POD_Code, sAir_POD, sSea_POL_Code, sSea_POL, sSea_POD_Code, sSea_POD, sMailAddress, txt_MailFrom.Text, txt_EngName.Text);
          //                         }
          //                         Application.DoEvents();
          //                        
          //                     }
          //                     dr_3.Close();
          //                }
          //                else 
          //                {
          //                    //## 대표 메일이 설정 안되있는 경우 
          //                    dr_3 = f_om_ptn_mail_body.get_PTN_Mail_GroupBy_PTNname_Data(sGroup_Mail_ID, sPartnerName, DefaultType);
          //                     if (dr_3.HasRows)
          //                     {
          //                         while (dr_3.Read())
          //                         {
          //                             wREP         = dr_3["check_rep"].ToString().Trim();
          //                             sMailAddress = dr_3["email"].ToString().Trim();
          //                             sPIC         = dr_3["pic"].ToString().Trim();
          //                             sNot_Used    = dr_3["not_used"].ToString().Trim();
          //
          //                             //## 메일 내용 
          //                             sOutlook_Body = MailContent(wName, wPosition, wMail, wMobile, wTel, sPartnerName, sPIC, sMailAddress, txt_Image_File.Text.Trim());
          //                         
          //                             //===== 메일 발송 시작
          //                             if (sMailAddress != "")
          //                                 //sMail_Send_Result = "Error";
          //                                 sMail_Send_Result = Mail_Send_PTN_Reusable(smtp, txt_MailFrom.Text, txt_EngName.Text, sMailAddress, sCcAddresses, sOutlook_Body, txt_Subject.Text, txt_Attach_File.Text);
          //                             else
          //                                 sMail_Send_Result = "Error";
          //
          //                             if (sMail_Send_Result == "OK")
          //                             {
          //                                 lst_Log.Items.Add(sMailAddress + " : OK");
          //                             }
          //                             else
          //                             {
          //                                 if (sNot_Used == "Y")
          //                                     lst_Log.Items.Add(sMailAddress + " : 사용 중지 업체");
          //                                 else if (sNot_Send == "Y")
          //                                     lst_Log.Items.Add(sMailAddress + " : Auto Mail 발송 금지");
          //                                 else
          //                                     lst_Log.Items.Add(sMailAddress + " : Error");
          //                             }
          //
          //                             //===== 발송 메일 수량
          //                             iMailAddressCount++;
          //
          //                             txt_Total_Count.Text = iMailAddressCount.ToString() + "/" + iMailAddressTotalCount.ToString();
          //
          //                             //===== 정상 메일인 경우에만 로그 저장
          //                             if (sMail_Send_Result == "OK")
          //                             {
          //                                 string sSea_POL = "", sSea_POD = "", sAir_POL = "", sAir_POD = "";
          //                                 string sAir_POL_Code = "", sAir_POD_Code = "", sSea_POL_Code = "", sSea_POD_Code = "";
          //                                 //===== 메일 로그 저장   
          //                                 sResult = f_om_mail_log.save_Mail_Port_Log(sNew_MailSend_SN, txt_Subject.Text, sAir_POL_Code, sAir_POL, sAir_POD_Code, sAir_POD, sSea_POL_Code, sSea_POL, sSea_POD_Code, sSea_POD, sMailAddress, txt_MailFrom.Text, txt_EngName.Text);
          //                             }
          //                             Application.DoEvents();
          //                        
          //                         }
          //                         dr_3.Close();
          //                         }//dr_3 while end
          //
          //                }
          //                dr_4.Close();
          //
          //                 
          //            }
          //           
          //          }
          //        dr_1.Close();
          //        }//===== if Check 된 그룹 메일만 전송 (그룹)
          //    }//===== for 문 (그룹)

            /*
            for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {
                    sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
                    dr_1 = f_om_ptn_mail_body.get_PTN_Mail_GroupBy_PTNname(sGroup_Mail_ID);
                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                                                   
                            sPartnerName = dr_1["ptn_name"].ToString().Trim();

                            dr_3 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sGroup_Mail_ID);
                             if (dr_3.HasRows)
                             {
                                 while (dr_3.Read())
                                 {
                                     wREP         = dr_3["check_rep"].ToString().Trim();
                                     sMailAddress = dr_3["email"].ToString().Trim();
                                     sPIC         = dr_3["pic"].ToString().Trim();


                                     //## 메일 내용 
                                     sOutlook_Body = MailContent(wName, wPosition, wMail, wMobile, wTel, sPartnerName, sPIC, sMailAddress);

                                    //## 메일 검사 (사용 중지 / 발송 금지 체크)
                                     if (dr_3["not_used"].ToString().Trim() == "Y")
                                         sNot_Used = "Y";
                                     if (dr_3["not_send"].ToString().Trim() == "Y")
                                         sNot_Send = "Y";

                                     //===== 메일 발송 시작
                                     if (sNot_Used == "N" && sNot_Send == "N")
                                         sMail_Send_Result = Mail_Send_PTN(txt_MailFrom.Text, txt_EngName.Text, sMailAddress, sCcAddresses, sOutlook_Body, txt_Subject.Text, txt_Attach_File.Text);
                                     else
                                         sMail_Send_Result = "Error";

                                     if (sMail_Send_Result == "OK")
                                     {
                                         lst_Log.Items.Add(sMailAddress + " : OK");
                                     }
                                     else
                                     {
                                         if (sNot_Used == "Y")
                                             lst_Log.Items.Add(sMailAddress + " : 사용 중지 업체");
                                         else if (sNot_Send == "Y")
                                             lst_Log.Items.Add(sMailAddress + " : Auto Mail 발송 금지");
                                         else
                                             lst_Log.Items.Add(sMailAddress + " : Error");
                                     }

                                     //===== 발송 메일 수량
                                     iMailAddressCount++;

                                     txt_Total_Count.Text = iMailAddressCount.ToString() + "/" + iMailAddressTotalCount.ToString();

                                     //===== 정상 메일인 경우에만 로그 저장
                                     if (sMail_Send_Result == "OK")
                                     {
                                         string sSea_POL = "", sSea_POD = "", sAir_POL = "", sAir_POD = "";
                                         string sAir_POL_Code = "", sAir_POD_Code = "", sSea_POL_Code = "", sSea_POD_Code = "";
                                         //===== 메일 로그 저장   
                                         sResult = f_om_mail_log.save_Mail_Port_Log(sNew_MailSend_SN, txt_Subject.Text.Replace("'", "''"), sAir_POL_Code, sAir_POL, sAir_POD_Code, sAir_POD, sSea_POL_Code, sSea_POL, sSea_POD_Code, sSea_POD, sMailAddress, txt_MailFrom.Text, txt_EngName.Text);
                                     }
                                     Application.DoEvents();
                                 }
                             }
                             dr_3.Close();
                            

                        }
                       
                      }
                    dr_1.Close();
                    }//===== if Check 된 그룹 메일만 전송 (그룹)
                }//===== for 문 (그룹)
            */
                //====================================================================================================
                //====================================================================================================
                //===== 그룹 메일 발송 끝                        
                //====================================================================================================
                //====================================================================================================



                //====================================================================================================
                //====================================================================================================
                //===== 단일 선택 메일 발송 시작            
                //====================================================================================================
                //====================================================================================================
                //===== 메일 주소 선택된 수만큼 메일 전송

            
                //====================================================================================================
                //====================================================================================================
                //===== 단일 선택 메일 발송 끝            
                //====================================================================================================
                //====================================================================================================


                lst_Log.Items.Add(" ");
                lst_Log.Items.Add("...............................Mail Send End.............................");

                //===== 메일 내용 로그 저장
                Mail_Contents_Log_Save(sNew_MailSend_SN);
                Application.DoEvents();

                //XtraMessageBox.Show("Mail sending is completed! ", "[ Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
           
        }

   

        private string MailContent(string wName, string wPosition, string wMail, string wMobile, string wTel, string sPartnerName, string sPIC, string sMailAddress, string ImgStr)
        {
            string sOutlook_Body = "";
            //===== 메일 내용
            sOutlook_Body = "<font size=2 face=Tahoma>";

            //===== 인사말
            if (sPIC.Trim() != "")
            {
                sOutlook_Body = sOutlook_Body + " Dear " + sPIC + ",<br/><br/>";             //===== PIC
            }
            else
            {
                sOutlook_Body = sOutlook_Body + " Dear " + sPartnerName + " Manager," + "<br/><br/>";             //===== PIC가 공백인 경우 회사명 + Manager 님 
            }

            sOutlook_Body = sOutlook_Body + mem_Body.Text.Replace("\n", "<br/>").Replace("'", "''");

            sOutlook_Body = sOutlook_Body + "";

            sOutlook_Body = sOutlook_Body + "<br>";
            //==== img 추가 
            if (ImgStr != "")
            {
                string[] lines = txt_Image_File.Text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
                string[] allowedFileNames = { "IMG_1", "IMG_2", "IMG_3", "IMG_4", "IMG_5", "IMG_6", "IMG_7", "IMG_8", "IMG_9", "IMG_10" };

           
                for (int i = 0; i < allowedFileNames.Length; i++)
                {
                    for (int j = 0; j < lines.Length; j++)
                    {
                        if (allowedFileNames[i] == lines[j].Substring(0, lines[j].LastIndexOf('.')).ToUpper())
                        {
                            sOutlook_Body += @"
                                            <tr>
                                                <td style='padding:12px; vertical-align:top;'>
                                                    <img src='http://www.iforman.co.kr/iforman/overseas/" + Common.comVarUserID + "/IMG_" + (j + 1) + @".jpg' 
                                                         alt='Forman Image' 
                                                         style='
                                                             width: 500px;
                                                             border-radius: 10px;
                                                             display: block;
                                                             object-fit: contain;
                                                         ' />
                                                </td>
                                            </tr>";
                        }
                    }
                }
            }




            //===== Body과 맺음말 사이 띄우기
            sOutlook_Body = sOutlook_Body + "<br/><br/><br/><br/><br/><br/><br/><br/><br/><br/>";

            //===== 맺음말
            sOutlook_Body = sOutlook_Body + mem_End.Text.Replace("\n", "<br/><br/>").Replace("unsubscribe", "<a href='http://www.iforman.co.kr/iforman/unsubscribe.asp?keycode=FORMAN5745@&sEmail=" + sMailAddress + "&sPtnName=" + sPartnerName + "'>unsubscribe </a>");
            
            sOutlook_Body = sOutlook_Body + "<br/><br/>";

            //==== 서명 
            sOutlook_Body += @"
                                            <br/><br/>
                                            <table style='font-family:Arial, sans-serif; font-size:13px; color:#000; line-height:1.6;'>
                                              <tr>
                                                <td style='padding-right:15px; vertical-align:top;'>
                                                  <img src='http://www.iforman.co.kr/iforman/assets/imgs/logo/forman57.png' alt='Forman Logo' style='width:130px;' />
                                                </td>
                                                <td style='vertical-align:top;'>
                                                  <div style='font-weight:bold; font-size:14px; color:#000;'>" + wName + @" 
                                                        <span style='font-weight:normal;'> | " + wPosition + @"  | Overseas Sales Dept.</span>
                                                      </div>
                                                      <div style='font-size:13px; font-weight:bold; margin-top:3px;'>FORMAN SHIPPING CO., LTD</div>
                                                      <div style='font-size:12px; margin:2px 0; font-weight:bold;'>NVOCC, FMC, AEO Certified 
                                                        <span style='font-weight:bold;'>(WCA ID : 59628 / JC Transnet : 152080)</span>
                                                      </div>
                                                      <div style='font-size:12px; margin-top:6px;'>
                                                        #1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO, SEONGDONG-GU, SEOUL Republic of KOREA
                                                      </div>
                                                      <div style='margin-top:6px; font-size:12px;'>
                                                        <strong>M</strong> " + wMobile + @" &nbsp;&nbsp;
                                                        <strong>T</strong> " + wTel + @" &nbsp;&nbsp;
                                                        <strong>F</strong> 02-775-9660 &nbsp;&nbsp;
                                                        <strong>E</strong> <a href='mailto:" + wMail + @"' style='color:#005bac; text-decoration:none;'>" + wMail + @"</a>
                                                      </div>
                                                      <div style='margin-top:10px; font-size:12px;'>
                                                        ★ <strong>Forman Online Service (FMOLS)</strong> - 
                                                        <a href='http://fmols.co.kr/partner' style='color:#005bac;'>http://fmols.co.kr/partner</a><br/>
                                                        <span style='font-size:11px; color:#555;'>Can search, view, & manage shipments by entering BL number</span>
                                                      </div>
                                                    </td>
                                                  </tr>
                                                </table>

                                                <br/><hr style='border:none; border-top:1px solid #ccc;'><br/>

                                                <p style='font-size:12px; color:#666;'>
                                                Forman Shipping & Air Co., Ltd. is committed to establishing a sound and ethical corporate culture.
                                                We firmly reject any solicitations from stakeholders that may compromise fairness in the course of our business operations, and we strictly prohibit the acceptance of any form of improper benefits, including but not limited to rebates or refunds.
                                                If you become aware of any conduct that violates these principles of fairness in dealings with our company, we kindly request that you report such matters promptly to the relevant authorities — including law enforcement or the Fair Trade Commission — and also notify us at +82-2-3708-1001.
                                                Thank you for your cooperation.
                                                </p>
                                                <br/><br/>
                                                ";



            sOutlook_Body = sOutlook_Body + "</font>";

            return sOutlook_Body;
        }
        public static string Mail_Send_PTN_Reusable(SmtpClient smtp, string sMailFrom, string sEngName, string sMailAddress,
                                                    string sCcAddresses, string sOutlook_Body, string sSubject, string sAttach_File)
        {
            using (MailMessage mail = new MailMessage())
            {
                try
                {
                    mail.From = new MailAddress(sMailFrom, sEngName, Encoding.UTF8);

                    // 수신자
                    if (!string.IsNullOrWhiteSpace(sMailAddress))
                    {
                        foreach (var to in sMailAddress.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                            mail.To.Add(to.Trim());
                    }

                    // CC 수신자
                    if (!string.IsNullOrWhiteSpace(sCcAddresses))
                    {
                        foreach (var cc in sCcAddresses.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                            mail.CC.Add(cc.Trim());
                    }

                    mail.Subject    = sSubject;
                    mail.Body       = sOutlook_Body;
                    mail.IsBodyHtml = true;
                    mail.BodyEncoding = Encoding.UTF8;
                    mail.SubjectEncoding = Encoding.UTF8;

                    // 첨부파일
                    if (!string.IsNullOrWhiteSpace(sAttach_File) && File.Exists(sAttach_File))
                        mail.Attachments.Add(new Attachment(sAttach_File));

                    smtp.Send(mail); // 재사용 SMTP 사용
                    return "OK";
                }
                catch (SmtpException)
                {
                    return "ERROR";
                }
            }
        }

        public static string Mail_Send_PTN(string sMailFrom, string sEngName, string sMailAddress, string sCcAddresses, string sOutlook_Body, string sSubject, string sAttach_File, string sImage_File)
        {          
            MailMessage mail = new MailMessage();            
          
            //===== 메일 송신자
            mail.From = new MailAddress(sMailFrom, sEngName, System.Text.Encoding.UTF8);                 

            //===== 메일 수신자
            //mail.To.Add(sMailAddress);
            //===== 수신자 (여러 명 가능: 콤마(,)로 구분)
            if (!string.IsNullOrWhiteSpace(sMailAddress))
            {
                string[] toList = sMailAddress.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string to in toList)
                {
                    mail.To.Add(to.Trim());
                }
            }

            //=====CC 수신자 (여러 명 가능: 콤마(,)로 구분)
           //if (!string.IsNullOrWhiteSpace(sCcAddresses))
           //{
           //    string[] ccList = sCcAddresses.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
           //    foreach (string cc in ccList)
           //    {
           //        mail.CC.Add(cc.Trim());
           //    }
           //}

            //===== BCC 수신자
            if (!string.IsNullOrWhiteSpace(sCcAddresses))
            {
                string[] bccList = sCcAddresses.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string bcc in bccList)
                {
                    mail.Bcc.Add(bcc.Trim());
                }
            }

            //===== 메일 제목
            mail.Subject = sSubject;

            mail.IsBodyHtml = true;

            mail.Body = sOutlook_Body;

            if (sAttach_File.Trim() != "")
            {
                System.Net.Mail.Attachment attachment;
                attachment = new System.Net.Mail.Attachment(@sAttach_File);
                mail.Attachments.Add(attachment);
            }


            //Attachment SendMail_Attach = new Attachment(new FileStream(@"D:\2021년 10월 4주차 물류동향 - [FORMAN].pdf", FileMode.Open, FileAccess.Read), "2021년 10월 4주차 물류동향 - [FORMAN].pdf"); //첨부파일            
            //mail.Attachments.Add(SendMail_Attach); //첨부파일추가 


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");
            
            try
            {                
                SmtpServer.Send(mail);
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

      
        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ NATION CODE1 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE2 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE3 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE4 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DEPARTURE PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ARRIVAL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }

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
            }


        }

     

      

        private void cmd_Close1_Click_1(object sender, EventArgs e)
        {

            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

      

      

        private void cmd_Quit_2_Click(object sender, EventArgs e)
        {
            pnl_Mail_Form_Search.Visible = false;
        }

        private void chk_All_Data_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form.Clear(); Application.DoEvents();
            grd_List_Mail_Form.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            if (chk_All_Data.Checked == true)
                dr_1 = f_om_mail_body.get_Mail_Body_All(DefaultType);
            else
                dr_1 = f_om_mail_body.get_Mail_Body(DefaultType);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form.DataSource = _tbl_Mail_Form;
            grd_List_Mail_Form_View.RefreshData();
            grd_List_Mail_Form.RefreshDataSource();
            grd_List_Mail_Form_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }        

        private void cmd_Search_Click(object sender, EventArgs e)
        {            
            //=====
            display_Mail_Form_Pannel();          
        }

        private void pnl_Mail_Form_Search_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Mail_Form_Search_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Form_Search.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Form_Search.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }


        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_Subject.Text     = "";
            mem_Body.Text        = "";
            txt_Attach_File.Text = "";
            txt_Image_File.Text  = "";
    
        }


        private void grd_List_Mail_Form_View_DoubleClick(object sender, EventArgs e)
        {
            int iRowHandle;
            string sMail_Seq, sW_ID, sMail_Memo;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            Application.DoEvents();

            //=====
            iRowHandle = grd_List_Mail_Form_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                sMail_Memo = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "mail_memo").ToString();
                sMail_Seq = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "mail_seq").ToString();
                sW_ID = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "w_id").ToString();

               


                //=====
                display_Body_Message(sMail_Seq, sW_ID);

                //=====
                pnl_Mail_Form_Search.Visible = false;

            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;
            
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form_Save.Clear(); Application.DoEvents();
            grd_List_Mail_Form_Save.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            //===== 본인 자료에만 업데이트 할 수 있음
            dr_1 = f_om_mail_body.get_Mail_Body(DefaultType);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq  = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID      = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Save_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form_Save.DataSource = _tbl_Mail_Form_Save;
            grd_List_Mail_Form_Save_View.RefreshData();
            grd_List_Mail_Form_Save.RefreshDataSource();
            grd_List_Mail_Form_Save_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();


            pnl_Mail_Form_Save.Location = new Point(440, 131);
            pnl_Mail_Form_Save.Visible = true;
        }

        private void Mail_Form_Save_Display_DataSet(string sArg_SEQ, string sMail_Memo, string sMail_Seq, string sArg_W_ID)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Form_Save.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["mail_memo"] = sMail_Memo;
            dt_row["mail_seq"] = sMail_Seq;
            dt_row["w_id"] = sArg_W_ID;

            _tbl_Mail_Form_Save.Rows.Add(dt_row);
        }

        private void pnl_Mail_Form_Save_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Mail_Form_Save_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Form_Save.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Form_Save.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Quit_3_Click(object sender, EventArgs e)
        {
            pnl_Mail_Form_Save.Visible = false;
        }

        private void cmd_Form_Save_Click(object sender, EventArgs e)
        {
            int iRowHandle, iTemp_No;
            string sMail_Seq, sMail_Memo, sTemp_No;

            //=====
            SqlDataReader dr_1 = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            Application.DoEvents();

            //=====
            iRowHandle = grd_List_Mail_Form_Save_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                sMail_Memo = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "mail_memo").ToString().Trim();
                sMail_Seq  = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "mail_seq").ToString().Trim();
                //sW_ID = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "w_id").ToString();

                if (sMail_Memo == "")
                {
                    XtraMessageBox.Show("You have to Insert Mail Form Name...! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                
                if(sMail_Seq=="")
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Do you want to create new Mail Form...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }

                    //===== Mail Seq 생성
                    dr_1 = f_om_mail_body.get_Mail_Body_Mail_Seq(DefaultType);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        //=====
                        sTemp_No = dr_1["MAIL_SEQ"].ToString().Trim();
                        iTemp_No = int.Parse(sTemp_No) + 1;
                        if (iTemp_No > 99)
                        {
                            sTemp_No = iTemp_No.ToString();
                        }
                        else if (iTemp_No > 9)
                        {
                            sTemp_No = "0" + iTemp_No.ToString();
                        }
                        else
                        {
                            sTemp_No = "00" + iTemp_No.ToString();
                        }

                        sMail_Seq = sTemp_No; 

                    }
                    else
                    {
                        sMail_Seq = "001";
                    }
                    
                }              
                else
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Do you want to overwrite the existing Mail Form...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }
                }
                Mail_Form_Save(sMail_Memo, sMail_Seq);

            }
            else
            {
                XtraMessageBox.Show("Select the Mail Form to save... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_New_Add_Click(object sender, EventArgs e)
        {
            int iHandle, iRowHandle;
            string  sSeq;

            grd_List_Mail_Form_Save_View.AddNewRow();
            iHandle = grd_List_Mail_Form_Save_View.GetRowHandle(grd_List_Mail_Form_Save_View.DataRowCount);                                       
            grd_List_Mail_Form_Save_View.SetRowCellValue(iHandle, grd_List_Mail_Form_Save_View.Columns["w_id"], Common.comVarUserID);
            sSeq = (grd_List_Mail_Form_Save_View.DataRowCount+1).ToString();
            grd_List_Mail_Form_Save_View.SetRowCellValue(iHandle, grd_List_Mail_Form_Save_View.Columns["seq"], Int32.Parse(sSeq).ToString("00"));     
            grd_List_Mail_Form_Save_View.RefreshData();
           
            iRowHandle = grd_List_Mail_Form_Save_View.DataRowCount-1;
            grd_List_Mail_Form_Save_View.FocusedRowHandle = iRowHandle;

            Application.DoEvents();
        }
        
        private void Mail_Form_Save(string sArg_Mail_Memo, string sArg_Mail_Seq)
        {
            //=====
            int iRowHandle, i_RowCount;
            string sResult;
            string sPOL, sPOD, sItem, sRemark, sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;
            string sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting;
            string sSEA_POL_Code, sSEA_POD_Code, sAIR_POL_Code, sAIR_POD_Code;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====  [ Greetings + Body ] & [Last Greetings ] Data 저장 ======
            //=====
            sResult = f_om_mail_body.delete_PTN_Mail_Body_Mail_Seq(sArg_Mail_Seq);

            //=====
            sResult = f_om_mail_body.save_Mail_Body_Mail_Seq(txt_Subject.Text.Trim().Replace("'", "''"), mem_Body.Text.Trim().Replace("'", "''"), mem_End.Text.Trim().Replace("'", "''"), sArg_Mail_Memo.Replace("'", "''"), sArg_Mail_Seq);


            //==================================================================
           
            sResult = f_om_mail_rate_sea_main.delete_PTN_Mail_Mail_Rate_SEA_Main_Mail_Seq(sArg_Mail_Seq);

            //sResult = f_om_mail_rate_sea_main.save_Mail_Rate_SEA_Main_Mail_Port_Seq(sSEA_POL_Code, sSEA_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Mail_Seq);

            //=====
            sResult = f_om_mail_rate_sea_sub.delete_PTN_Mail_Mail_Rate_SEA_Sub_Mail_Seq(sArg_Mail_Seq);

          


            pnl_Mail_Form_Save.Visible = false;

            XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        //===== 메일 발송시 발송 내용 저장
        private void Mail_Contents_Log_Save(string sArg_Send_No)
        {
            //=====
            int iRowHandle, i_RowCount;
            string sResult;
            string sPOL, sPOD, sItem, sRemark, sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;
            string sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting;
            string sSEA_POL_Code, sSEA_POD_Code, sAIR_POL_Code, sAIR_POD_Code;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====  [ Greetings + Body ] & [Last Greetings ] Data 저장 ======           

            sResult = f_om_mail_sendlog_body.save_Mail_Body_Mail_Seq(txt_Subject.Text.Trim().Replace("'", "''"), mem_Body.Text.Trim().Replace("'",""), mem_End.Text.Trim(), sArg_Send_No);


            //==================================================================

           // sResult = f_om_mail_sendlog_rate_sea_main.save_Mail_Rate_SEA_Main_Mail_Port_Seq(sSEA_POL_Code, sSEA_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Send_No);           

           

            pnl_Mail_Form_Save.Visible = false;

            XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

      
      

        private void cmd_Attach_File_Click(object sender, EventArgs e)
        {
           
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ Attach File ]";
            _fileDialog.Filter = "All File|*.*";

            if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
              
                txt_Attach_File.Text = _fileDialog.FileName;
                //txt_Attach_File.Text = _fileDialog.SafeFileName;

            }
           
        }

        private void cmd_Image_File_Click(object sender, EventArgs e)
        {
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ Image Files ]";
            _fileDialog.Filter = "Image Files (*.jpg; *.png)|*.jpg;*.png";
            _fileDialog.Multiselect = true;

            if (_fileDialog.ShowDialog() == DialogResult.OK)
            {
                string[] selectedFiles = _fileDialog.FileNames;

                // ##파일 개수 체크
                if (selectedFiles.Length > 10)
                {
                    MessageBox.Show("최대 10개 까지만 선택할 수 있습니다.", "파일 선택 제한", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txt_Image_File.Text = "";
                    return;
                }

                // ## 기존 폴더 삭제 
              // string DelFolderUrl = "http://www.iforman.co.kr/iforman/mailImg.asp" +
              //    "?keycode=FORMAN5745@" +
              //    "&func=IMGSFOLDERDEL" +
              //    "&sUserID=" + Common.comVarUserID;
              //
              // using (WebClient client = new WebClient())
              // {
              //     string result = client.DownloadString(DelFolderUrl);
              //     Console.WriteLine("폴더삭제 응답11: " + result);
              // }

                // ## 업로드 시작 전에 파일명 체크
                string[] allowedFileNames = { "IMG_1", "IMG_2", "IMG_3", "IMG_4", "IMG_5", "IMG_6", "IMG_7", "IMG_8", "IMG_9", "IMG_10" };

                for (int i = 0; i < selectedFiles.Length; i++)
                {
                    string filePath = selectedFiles[i];
                    string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(filePath).ToUpper();

                    bool valid = false;
                    for (int j = 0; j < allowedFileNames.Length; j++)
                    {
                        if (fileNameWithoutExtension == allowedFileNames[j])
                        {
                            valid = true;
                            break;
                        }
                    }

                    if (!valid)
                    {
                        MessageBox.Show("img_1 ~ img_10 파일명으로만 업로드 가능합니다.\n잘못된 파일: " + fileNameWithoutExtension);
                        txt_Image_File.Text = "";
                        return;
                    }
                }


                txt_Image_File.Text = "";
                //## 이미지 전송
                using (WebClient client = new WebClient())
                {
                    int cnt = 1;
                    foreach (string file in selectedFiles)
                    {
                        try
                        {
                            byte[] fileData = File.ReadAllBytes(file);
                            if (fileData.Length == 0) continue;

                             FileInfo fileInfo = new FileInfo(file);
                            if (fileInfo.Length > 300 * 1024)  // 200KB
                            {
                                MessageBox.Show("[용량 제한] 이미지당 300kb이하로 준비 해주세요...! ");
                                txt_Image_File.Text = "";
                                return;  // 파일 크기가 130KB를 초과하면 스킵
                            }

                            // 확장자 제외 서버 파일명 생성
                            string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(file);
                            string serverFileName = "img_" + cnt+".jpg"; 
                            string uploadUrl = "http://www.iforman.co.kr/iforman/mailImg.asp" +
                                            "?keycode=FORMAN5745@" +
                                            "&sUserID=" + Common.comVarUserID +
                                            "&sFileName=" + serverFileName.ToUpper();

                            // POST 전송
                            client.Headers.Add("Content-Type", "application/octet-stream");
                            byte[] response = client.UploadData(uploadUrl, "POST", fileData);

                            string result = System.Text.Encoding.UTF8.GetString(response);
                            Console.WriteLine("서버 응답: " + result);

                            // 파일명만 추출
                            string fileNameOnly = Path.GetFileName(file);
                            if (txt_Image_File.Text != "")
                                txt_Image_File.Text += Environment.NewLine;
                            txt_Image_File.Text += fileNameOnly;

                            // 로컬 파일경로 저장
                            //if (file != "")
                            //    ImgsLocalPath += Environment.NewLine;
                            //ImgsLocalPath += file;

                            cnt++;
                        }
                        catch (WebException ex)
                        {
                            txt_Image_File.Text = "";
                            // WebException은 HTTP 요청 실패 시 발생합니다.
                            using (var stream = ex.Response.GetResponseStream())
                            using (var reader = new StreamReader(stream))
                            {
                                string errorResponse = reader.ReadToEnd();
                               // Console.WriteLine("서버 응답: " + errorResponse);
                            }

                            //MessageBox.Show("업로드 실패: " + ex.Message + "\n" + errorResponse);
                        }
                        catch (Exception ex)
                        {
                            //MessageBox.Show("예외 발생: " + ex.Message);
                        }
                    }
                }
            }
        }

        private void btn_logclose_Click(object sender, EventArgs e)
        {
            panel_Log.Visible = false;
        }

        private void panel_Log_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void panel_Log_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                panel_Log.Left += e.X - PanelMouseDownLocation.X;
                panel_Log.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        //private void cmd_Mail_Preview_Click(object sender, EventArgs e)
        //{
        //    pnl_preview.Visible = false;
        //    SqlDataReader dr_1;
        //    string sOutlook_Body = "";
        //    string wName     = "";
        //    string wPosition = "";
        //    string wMail     = "";
        //    string wMobile   = "";
        //    string wTel      = "";
        //
        //    int centerX = (this.ClientSize.Width - pnl_preview.Width) / 2;
        //    int centerY = (this.ClientSize.Height - pnl_preview.Height) / 2;
        //
        //    pnl_preview.Location = new Point(centerX, centerY);
        //    pnl_preview.Visible = true;
        //    
        //    dr_1 = f_co_user.get_USER(Common.comVarUserID);
        //     if (dr_1.HasRows)
        //     {
        //         dr_1.Read();
        //         wName     = dr_1["user_ename"].ToString().Trim();
        //         wPosition = dr_1["position_id"].ToString().Trim();
        //         wMail     = dr_1["email"].ToString().Trim();
        //         wMobile   = dr_1["mobile"].ToString().Trim();
        //         wTel      = dr_1["tel"].ToString().Trim();
        //     }
        //     dr_1.Close();
        //
        //     if (wPosition == "10") wPosition = "Director";
        //     else if (wPosition == "15") wPosition = "Director";
        //     else if (wPosition == "16") wPosition = "Deputy General Manager";
        //     else if (wPosition == "17") wPosition = "Manager";
        //     else if (wPosition == "18") wPosition = "Assistant Manager";
        //     else if (wPosition == "19") wPosition = "Senior Staff";
        //     else if (wPosition == "20") wPosition = "Staff";
        //    
        //    //===== 메일 내용
        //     sOutlook_Body = MailContent(wName, wPosition, wMail, wMobile, wTel, "[파트너 회사명]", "[담당자명]", "", txt_Image_File.Text.Trim());
        //
        //    pnl_web.DocumentText = sOutlook_Body;
        //    Application.DoEvents();
        //
        //}

 
     

        private void pnl_preview_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_preview_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_preview.Left += e.X - PanelMouseDownLocation.X;
                pnl_preview.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void priveiwer_close_Click(object sender, EventArgs e)
        {
            pnl_preview.Visible = false;
        }

       

      

        private void display_Body_Message_Log(string sArg_Send_No)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject_2.Text = ""; mem_Body_2.Text = ""; mem_End_2.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_sendlog_body.get_Mail_Body_Mail_Seq(sArg_Send_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject_2.Text = dr_1["SUBJECT"].ToString().Trim().Replace("'", "''");
                mem_Body_2.Text    = dr_1["G_BODY"].ToString().Trim().Replace("'", "''");
                mem_End_2.Text     = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }



        private void cmd_Log_Close_Click(object sender, EventArgs e)
        {
            pnl_Mail_Log_Form.Visible = false;
        }

        private void pnl_Mail_Log_Form_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;


        }

        private void pnl_Mail_Log_Form_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Log_Form.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Log_Form.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void btn_makemail_Click(object sender, EventArgs e)
        {

            if (grd_List_Group_Mail_View.RowCount <= 0)
            {
                XtraMessageBox.Show("메일 리스트가 없습니다...!  ", "[ Err ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }


            //===== 아웃룩 실행중 : 1,3         실행중이 아님 : 0,2  ===== 오피스 버전에 따라 다름
            if (Process.GetProcessesByName("OUTLOOK").Count().Equals(0) || Process.GetProcessesByName("OUTLOOK").Count().Equals(2))
            {
                Process.Start("outlook.exe");

                XtraMessageBox.Show("Outlook Start....  ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }


           if (Common.comVarUserDEPT == "영업팀")
           {
               string input = txt_count.Text.Trim();
               int result;

               if (int.TryParse(input, out result))
               {
                   // 정수
                   MailMake_sales(result);
               }
               else
               {
                   XtraMessageBox.Show("그룹에 분할 될 갯수가 정수가 아닙니다....!  ", "[ err ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                   txt_count.Focus();
                   return;
               }
           }
           else
           {
               MailMake_overseas();
           }

           

            Application.DoEvents();


        }

        private void MailMake_sales(int sCnt){
          

            string sEmail = "";
            List<string> bccList = new List<string>();

            for (int i = 0; i < grd_List_Group_Mail_View.RowCount ; i++)  
            {
                int rowHandle = grd_List_Group_Mail_View.GetVisibleRowHandle(i);

                object cellValue = grd_List_Group_Mail_View.GetRowCellValue(rowHandle, "email");

                if (cellValue != null)
                {
                    sEmail = cellValue.ToString().Trim();
                    if (!string.IsNullOrEmpty(sEmail))
                    {
                        bccList.Add(sEmail);
                    }
                }
                // 40명씩 또는 마지막 행일 때 전송
                if (bccList.Count == sCnt || i == grd_List_Group_Mail_View.RowCount - 1)
                {
                    try
                    {
                        Microsoft.Office.Interop.Outlook.Application outApp = Marshal.GetActiveObject("Outlook.Application") as Microsoft.Office.Interop.Outlook.Application;
                        Microsoft.Office.Interop.Outlook.MailItem mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outApp.CreateItem(Microsoft.Office.Interop.Outlook.OlItemType.olMailItem);

                        Microsoft.Office.Interop.Outlook.Accounts accounts = outApp.Session.Accounts;
                        foreach (Microsoft.Office.Interop.Outlook.Account account in accounts)
                        {
                            if (account.SmtpAddress.Equals("TOP@iforman.co.kr", StringComparison.OrdinalIgnoreCase))
                            {
                                mailItem.SendUsingAccount = account;
                                break;
                            }
                        }

                        mailItem.To       = "Top - Forman Shipping Sales Dept <TOP@iforman.co.kr>";
                        mailItem.Subject  = txt_Subject.Text;
                        mailItem.HTMLBody = @"
                                            <div style='font-family:맑은 고딕, Malgun Gothic, sans-serif; font-size:10pt; white-space:pre-wrap;'>
                                            " + System.Net.WebUtility.HtmlEncode(mem_Body.Text).Replace("\n", "<br/>") + @"
                                            </div>";
                        // 첨부파일
                        if (!string.IsNullOrWhiteSpace(txt_Attach_File.Text) && File.Exists(txt_Attach_File.Text))
                        {
                            mailItem.Attachments.Add(txt_Attach_File.Text, Microsoft.Office.Interop.Outlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
                        }

                        // 서명 파일 경로
                        string signatureFile = @"C:\sign\TOP.htm";
                        if (!File.Exists(signatureFile))
                        {
                            XtraMessageBox.Show("서명이 존재하지 않습니다...!  ", "[ Err ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }

                        // 한글 인코딩 EUC-KR
                        string signatureHtml = File.ReadAllText(signatureFile, Encoding.GetEncoding("euc-kr"));
                        mailItem.HTMLBody += signatureHtml;
                  
                        //ailItem.HTMLBody += @"
                        //                   <br/><br/>
                        //                   <div style='font-family:맑은 고딕, Malgun Gothic, sans-serif; font-size:10pt; color:#333;'>
                        //
                        //                     <table style='width:100%; max-width:650px; font-size:10pt; line-height:1.8; border-collapse:collapse;'>
                        //                       <tr>
                        //                         <td style='vertical-align:top; padding:10px 20px 10px 0; width:150px; text-align:center;'>
                        //                           <img src='http://www.iforman.co.kr/iforman/assets/imgs/logo/forman57.png' alt='Forman Logo' style='width:120px; border:none;' />
                        //                         </td>
                        //                         <td style='vertical-align:top; padding:10px 0;'>
                        //                           <div style='font-size:10.5pt; font-weight:bold; color:#222;'>
                        //                             서 민 성 <span style='font-weight:normal; font-size:10pt; color:#555;'>차장 | 국내영업팀</span>  
                        //                             Top, Seo <span style='font-weight:normal; font-size:10pt; color:#555;'>Deputy General Manager | Sales Dept.</span>
                        //                           </div>
                        //                           <div style='font-family:돋움, Dotum, sans-serif; font-size:10.2pt; font-weight:600; color:#1a1a1a; margin-top:8px;'>포맨해운항공</div>
                        //                           <div style='font-size:9.8pt; color:#222; font-weight:600; margin-top:10px; letter-spacing:0.3px;'>
                        //                             NVOCC, FMC, AEO Certified
                        //                           </div>
                        //                           <div style='font-size:9.8pt; color:#222; margin-top:6px; line-height:1.6; font-weight:500;'>
                        //                             #1201, SEOULFOREST-IT VALLEY, 77, SEONGSUIL-RO, SEONGDONG-GU, SEOUL, Republic of KOREA
                        //                           </div>
                        //                           <div style='margin-top:8px; font-size:9.5pt; color:#222; font-weight:500;'>
                        //                             <strong>M</strong> 010-6393-8900 &nbsp;&nbsp;
                        //                             <strong>T</strong> 02-3708-1036 &nbsp;&nbsp;
                        //                             <strong>F</strong> 02-775-9660 &nbsp;&nbsp;
                        //                             <strong>E</strong> <a href='mailto:top@iforman.co.kr' style='color:#1a3c8c; text-decoration:none; font-weight:600;'>top@iforman.co.kr</a>
                        //                           </div>
                        //                         </td>
                        //                       </tr>
                        //                     </table>
                        //
                        //                     <hr style='margin:24px 0; border:none; border-top:1px solid #ccc;' />
                        //
                        //                     <div style='font-size:8pt; color:#666; line-height:1.7;'>
                        //                       (주)포맨해운항공은 건전한 기업문화를 정립하고 이를 이해관계자로부터 부당한 청탁수용 방지를 위한 원칙을 엄격히 실천하고 있습니다.<br/>
                        //                       불공정 이익(리베이트 또는 반환금 등)을 수수하지 않음을 약속드립니다.<br/>
                        //                       업무상 거래에 있어 상기의 원칙에 위배되는 행위를 접하셨거나 관련 신고가 있을 경우 즉시 수사기관, 공정거래위원회 등의 관계기관 또는<br/>
                        //                       <strong>02-3708-1001</strong>로 해당 사실을 신고하여주시길 부탁드리겠습니다. 감사합니다.
                        //                     </div>
                        //
                        //                   </div>";



                        //mailItem.Importance = Microsoft.Office.Interop.Outlook.OlImportance.olImportanceLow;// 중요도 낮음
                        //mailItem.Importance = Microsoft.Office.Interop.Outlook.OlImportance.olImportanceNormal;    // 기본값 (보통)
                        //mailItem.Importance = Microsoft.Office.Interop.Outlook.OlImportance.olImportanceHigh;      // 중요도 높음
                        mailItem.Importance = Microsoft.Office.Interop.Outlook.OlImportance.olImportanceNormal;

                    

                        foreach (string email in bccList)
                        {
                            if (!string.IsNullOrWhiteSpace(email))
                            {
                                Microsoft.Office.Interop.Outlook.Recipient recip = mailItem.Recipients.Add(email.Trim());
                                recip.Type = (int)Microsoft.Office.Interop.Outlook.OlMailRecipientType.olBCC;
                            }
                        }

                        mailItem.Display(false); // true 는 하나씩 진행됨 
                      
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("메일 전송 중 오류: " + ex.Message);
                    }
                    bccList.Clear(); //  초기화
                }
            }// FOR END
        }

        private void MailMake_overseas()
        {
            SqlDataReader dr_1 = null;
            List<string> reciveList = new List<string>();
            List<string> ccList = new List<string>();

            string wName     = "";
            string wPosition = "";
            string wMail     = "";
            string wMobile   = "";
            string wTel      = "";

            string sPtnName  = "";
            string sRep      = "";
            string sPic      = "";
            string sMail     = "";

            string sPicREP = "";

            dr_1 = f_co_user.get_USER(Common.comVarUserID);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                wName     = dr_1["user_ename"].ToString().Trim();
                wPosition = dr_1["position_id"].ToString().Trim();
                wMail     = dr_1["email"].ToString().Trim();
                wMobile   = dr_1["mobile"].ToString().Trim();
                wTel      = dr_1["tel"].ToString().Trim();
            }
            dr_1.Close();

            if (wPosition == "10") wPosition = "Director";
            else if (wPosition == "15") wPosition = "Director";
            else if (wPosition == "16") wPosition = "Deputy General Manager";
            else if (wPosition == "17") wPosition = "Manager";
            else if (wPosition == "18") wPosition = "Assistant Manager";
            else if (wPosition == "19") wPosition = "Senior Staff";
            else if (wPosition == "20") wPosition = "Staff";

        
            GridView view = grd_List_Group_Mail_View;
            view.ExpandAllGroups();
            Dictionary<string, bool> groupHasY = new Dictionary<string, bool>();



            //그룹에 대표자 없는(Y)  체크 
            for (int rowHandle = 0; rowHandle < view.RowCount; rowHandle++)
            {
                 if (view.IsDataRow(rowHandle)) 
                {
                    sPtnName = view.GetRowCellValue(rowHandle, "ptn_name").ToString().Trim();
                    sRep     = view.GetRowCellValue(rowHandle, "grRep").ToString().Trim().ToUpper();

                    if (!groupHasY.ContainsKey(sPtnName))
                        groupHasY[sPtnName] = false;

                    if (sRep == "Y")
                        groupHasY[sPtnName] = true;
                }
            }

            //그룹에 대표자 없는(Y) 진행 여부 확인 
            foreach (var kvp in groupHasY)
            {
                string groupName = kvp.Key;
                bool hasY        = kvp.Value;

                if (!hasY)
                {
                    //===== 메일 전송 여부 확인
                    DialogResult sYesNo = XtraMessageBox.Show("[ " + groupName + " ] 해당 그룹에 대표자가 설정되어 있지 않습니다. 그래도 진행하시겠습니까? ", "[ Check ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;
                }
            }

            sPtnName = "";
            sRep     = "";
            sPic     = "";
            sMail    = "";
            sPicREP  = "";

            //## 대표자 있는 그룹 진행 
           foreach (var kvp in groupHasY)
            {
                string groupName    = kvp.Key;
                bool hasY           = kvp.Value;
               

                if (hasY)
                {
                    reciveList.Clear();
                    ccList.Clear();
                    sPicREP = "";
                    for (int rowHandle = 0; rowHandle < view.RowCount; rowHandle++)
                    {
                        if (view.IsDataRow(rowHandle))
                        {
                            sPtnName = view.GetRowCellValue(rowHandle, "ptn_name").ToString().Trim();
                           
                            if (sPtnName == groupName)
                            {
                               
                                 sRep     = view.GetRowCellValue(rowHandle, "grRep").ToString().Trim().ToUpper();
                                 sPic     = view.GetRowCellValue(rowHandle, "pic").ToString().Trim();
                                 sMail    = view.GetRowCellValue(rowHandle, "email").ToString().Trim();
                             
                                if (sRep == "Y")
                                 {
                                     reciveList.Add(sMail);
                                     if (sPicREP == "")
                                     {
                                         sPicREP = sPic;
                                     }
                                     else
                                     {
                                         sPicREP = sPicREP + ", "+sPic;
                                     }
                                 }
                                 else
                                 {
                                     ccList.Add(sMail);
                                 }

                            }
                        }
                    } // Grid for end 

                        if (sPicREP == "")
                        {
                            if (groupName!="")
                            {
                                sPicREP = groupName;
                            }
                            else
                            {
                                sPicREP = "Manager ";
                            }
                        }

                      // 보내는사람 
                      Microsoft.Office.Interop.Outlook.Application outApp = Marshal.GetActiveObject("Outlook.Application") as Microsoft.Office.Interop.Outlook.Application;
                      Microsoft.Office.Interop.Outlook.MailItem mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outApp.CreateItem(Microsoft.Office.Interop.Outlook.OlItemType.olMailItem);

                      Microsoft.Office.Interop.Outlook.Accounts accounts = outApp.Session.Accounts;
                      foreach (Microsoft.Office.Interop.Outlook.Account account in accounts)
                      {
                          if (account.SmtpAddress.Equals(txt_MailFrom.Text, StringComparison.OrdinalIgnoreCase))
                          {
                              mailItem.SendUsingAccount = account;
                              break;
                          }
                      }

                      mailItem.To = string.Join(";", reciveList);
                      mailItem.CC = string.Join(";", ccList);
                      mailItem.Subject = txt_Subject.Text;
                      mailItem.HTMLBody = MailContent(wName, wPosition, wMail, wMobile, wTel, sPtnName, sPicREP, string.Join(",", reciveList.Concat(ccList)), txt_Image_File.Text.Trim());

                      // 첨부파일
                      if (!string.IsNullOrWhiteSpace(txt_Attach_File.Text) && File.Exists(txt_Attach_File.Text))
                      {
                          mailItem.Attachments.Add(txt_Attach_File.Text, Microsoft.Office.Interop.Outlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
                      }

                      mailItem.Display(false); // true 는 하나씩 진행됨 
                }
            }// 대표자 있는 for end

            sPtnName = "";
            sRep     = "";
            sPic     = "";
            sMail    = "";
            sPicREP  = "";
            //## 대표자 없는 그룹 진행 
            foreach (var kvp in groupHasY)
            {
                string groupName = kvp.Key;
                bool hasY = kvp.Value;

                if (!hasY)
                {
                    for (int rowHandle = 0; rowHandle < view.RowCount; rowHandle++)
                    {
                        if (view.IsDataRow(rowHandle))
                        {
                            sPtnName = view.GetRowCellValue(rowHandle, "ptn_name").ToString().Trim();
                           
                            if (sPtnName == groupName)
                            {
                                 sRep     = view.GetRowCellValue(rowHandle, "grRep").ToString().Trim().ToUpper();
                                 sPic     = view.GetRowCellValue(rowHandle, "pic").ToString().Trim();
                                 sMail    = view.GetRowCellValue(rowHandle, "email").ToString().Trim();
                             
                                if (sPic != "")
                                {
                                    sPicREP = sPic;
                                }
                                else if (sPtnName != "")
                                {
                                    sPicREP = sPtnName;
                                }
                                else
                                {
                                    sPicREP = "Manager ";
                                }

                                // 보내는사람 
                                Microsoft.Office.Interop.Outlook.Application outApp = Marshal.GetActiveObject("Outlook.Application") as Microsoft.Office.Interop.Outlook.Application;
                                Microsoft.Office.Interop.Outlook.MailItem mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outApp.CreateItem(Microsoft.Office.Interop.Outlook.OlItemType.olMailItem);

                                Microsoft.Office.Interop.Outlook.Accounts accounts = outApp.Session.Accounts;
                                foreach (Microsoft.Office.Interop.Outlook.Account account in accounts)
                                {
                                    if (account.SmtpAddress.Equals(txt_MailFrom.Text, StringComparison.OrdinalIgnoreCase))
                                    {
                                        mailItem.SendUsingAccount = account;
                                        break;
                                    }
                                }

                                mailItem.To       = sMail;
                                mailItem.Subject  = txt_Subject.Text;
                                mailItem.HTMLBody = MailContent(wName, wPosition, wMail, wMobile, wTel, sPtnName, sPicREP, sMail, txt_Image_File.Text.Trim());
                               
                                // 첨부파일
                                if (!string.IsNullOrWhiteSpace(txt_Attach_File.Text) && File.Exists(txt_Attach_File.Text))
                                {
                                    mailItem.Attachments.Add(txt_Attach_File.Text, Microsoft.Office.Interop.Outlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
                                }

                                 mailItem.Display(false); // true 는 하나씩 진행됨 
                            }
                        }
                    }
                }
            }// 대표자 없는 for end

        }

        private void Form1_DragDrop(object sender, DragEventArgs e)
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);

            try
            {
               
                foreach (string file in files)
                {
                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                    grd_List_Group_Mail.DataSource = null;
                    if (Common.comVarUserDEPT == "영업팀")
                    {
                        grd_List_Group_Mail.DataSource = ExcelRead_PTN_HEAD_SALES(file, _tbl_Group_Mail_Address);
                    }
                    else
                    {
                        grd_List_Group_Mail.DataSource = ExcelRead_PTN_HEAD_OVERSEAS(file, _tbl_Group_Mail_Address);
                    }
                   
                    grd_List_Group_Mail_View.RefreshData();
                    grd_List_Group_Mail.RefreshDataSource();
                    Cursor.Current = Cursors.Default; Application.DoEvents();
                }
            }
            catch (Exception ee)
            {
                Console.WriteLine("예외가 발생한 곳(line): {0}", ee.StackTrace);

                DevExpress.XtraEditors.XtraMessageBox.Show("Excel err....!", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);

            }

        }

        

        private void Form1_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
        }

        private object ExcelRead_PTN_HEAD_SALES(string strFilePath, DataTable _tbl_MAIL)
        {
            //===== 엑셀 문서 내용 추출
            IWorkbook workbook = null;
            ISheet sheet = null;
            string value = "";
            //string[,] GridARR;

            DataRow dt_row = null;


            try
            {
                using (FileStream fileStream = new FileStream(strFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    string extension = Path.GetExtension(strFilePath);

                    if (extension == ".xls" || extension == ".XLS")
                    {
                        workbook = new HSSFWorkbook(fileStream);
                    }
                    else if (extension == ".xlsx" || extension == ".XLSX")
                    {
                        workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(fileStream);
                    }
                    else
                    {
                        XtraMessageBox.Show("Only Excel files can be selected ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    }

                    string headerName = "";
                    int startRow = 0;
                    int indexcode = -1;
                    int sTotal = 1;


                    if (!string.IsNullOrEmpty(strFilePath))
                    {

                        sheet = workbook.GetSheetAt(0);

                        _tbl_MAIL.Clear();
                        // A 헤더에 해당하는 열의 인덱스 찾기
                        for (int row = 0; row <= 100; row++)
                        {
                            for (int col = 0; col <= 100; col++)
                            {
                                headerName = "";
                                IRow currentRow = sheet.GetRow(row);
                                // 공백 행인지 확인하고, 공백 행이라면 처리를 건너뜁니다.

                                if (currentRow != null)
                                {
                                    ICell cell = sheet.GetRow(row).GetCell(col);
                                    if (cell != null && cell.CellType == CellType.String)
                                    {
                                        headerName = cell.StringCellValue.ToString().ToUpper().Trim();
                                        if (headerName.ToUpper().Trim().Replace(" ","") == "PICMAIL") indexcode = col;
                                        startRow = row;
                                    }
                                }
                            }
                            if (indexcode > -1) break;
                        }

                        if(indexcode < 0){
                             MessageBox.Show("첫번째 시트에 PIC Mail 헤더가 존재 하지 않습니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                             return null;
                        }


                        //=====
                        if (!string.IsNullOrEmpty(strFilePath))
                        {
                            //===== Sheet 존재 여부 체크        
                            sheet = workbook.GetSheetAt(0);

                            //===== 2번째 행까지 제목. 3번째 행부터 데이터 시작하는 경우 row=2.
                            for (int row = startRow + 1; row <= sheet.LastRowNum; row++)
                            {
                                if (sheet.GetRow(row) == null) continue;
                                //if (sheet.GetRow(row).GetCell(0) == null) continue;

                                for (int col = 0; col <= sheet.GetRow(row).LastCellNum - 1; col++)
                                {
                                    value = "";
                                    if (sheet.GetRow(row) != null)
                                    {
                                        ICell cell = sheet.GetRow(row).GetCell(col);

                                        if (cell != null)
                                        {

                                            switch (cell.CellType)
                                            {
                                                case CellType.String:
                                                    value = cell.StringCellValue.Trim();
                                                    break;
                                                case CellType.Numeric:

                                                    DataFormatter dataFormatter;
                                                    if (DateUtil.IsCellDateFormatted(cell))
                                                    {
                                                        value = cell.DateCellValue.ToString("yyyy-MM-dd").Replace("'", ""); ;
                                                    }
                                                    else
                                                    {
                                                        value = cell.NumericCellValue.ToString(CultureInfo.InvariantCulture);
                                                    }
                                                    break;


                                                case CellType.Formula:
                                                    switch (cell.CachedFormulaResultType)
                                                    {
                                                        case CellType.String:
                                                            value = cell.StringCellValue.Trim();
                                                            break;
                                                        case CellType.Numeric:
                                                            //excel trigger is probably out-of-date
                                                            value = (cell.CellFormula == "TODAY()" ? DateTime.Today.ToOADate() : cell.NumericCellValue).ToString().Trim();
                                                            break;
                                                        case CellType.Error:
                                                            value = "#N/A";
                                                            break;
                                                    }
                                                    break;

                                                case CellType.Boolean:
                                                    value = cell.BooleanCellValue.ToString().Trim();
                                                    break;

                                                case CellType.Error:
                                                    value = "#N/A";
                                                    break;

                                                default:
                                                    value = cell.StringCellValue.ToUpper().Trim();
                                                    break;
                                            }//end switch
                                        }
                                    }


                                    if (col == indexcode)
                                    {
                                        if (value.ToString().Trim() != "")
                                        {
                                            if (value.ToString().Trim().Contains(";"))
                                            {
                                                string[] parts = value.ToString().Trim().Split(';');

                                                foreach (string part in parts)
                                                {
                                                    dt_row = _tbl_MAIL.NewRow();
                                                    dt_row["seq"] = sTotal++;
                                                    dt_row["email"] = part.ToString().Trim().Replace("'", "").Replace("\"", "");

                                                    // 중복 체크 부분
                                                    bool isDuplicate = false;
                                                    foreach (DataRow existingRow in _tbl_MAIL.Rows)
                                                    {
                                                        if (existingRow["email"].ToString() == part.ToString().Trim().Replace("'", "").Replace("\"", ""))
                                                        {
                                                            isDuplicate = true;
                                                            break; // 중복이 발견되면 더 이상 확인할 필요 없음
                                                        }
                                                    }

                                                    if (isDuplicate)
                                                    {
                                                        continue; // 중복된 이메일은 무시
                                                    }
                                                    else
                                                    {
                                                        _tbl_MAIL.Rows.Add(dt_row);
                                                    }
                                                }
                                            }
                                            else if (value.ToString().Trim().Contains(","))
                                            {
                                                string[] parts = value.ToString().Trim().Split(',');

                                                foreach (string part in parts)
                                                {
                                                    dt_row = _tbl_MAIL.NewRow();
                                                    dt_row["seq"] = sTotal++;
                                                    dt_row["email"] = part.ToString().Trim().Replace("'", "").Replace("\"", "");

                                                    // 중복 체크 부분
                                                    bool isDuplicate = false;
                                                    foreach (DataRow existingRow in _tbl_MAIL.Rows)
                                                    {
                                                        if (existingRow["email"].ToString() == part.ToString().Trim().Replace("'", "").Replace("\"", ""))
                                                        {
                                                            isDuplicate = true;
                                                            break; // 중복이 발견되면 더 이상 확인할 필요 없음
                                                        }
                                                    }

                                                    if (isDuplicate)
                                                    {
                                                        continue; // 중복된 이메일은 무시
                                                    }
                                                    else
                                                    {
                                                        _tbl_MAIL.Rows.Add(dt_row);
                                                    }
                                                }
                                            }
                                            else
                                            {
                                                dt_row = _tbl_MAIL.NewRow();
                                                dt_row["seq"] = sTotal++;
                                                dt_row["email"] = value.ToString().Trim().Replace("'", "").Replace("\"", "");

                                                // 중복 체크 부분
                                                bool isDuplicate = false;
                                                foreach (DataRow existingRow in _tbl_MAIL.Rows)
                                                {
                                                    if (existingRow["email"].ToString() == value.ToString().Trim().Replace("'", "").Replace("\"", ""))
                                                    {
                                                        isDuplicate = true;
                                                        break; // 중복이 발견되면 더 이상 확인할 필요 없음
                                                    }
                                                }

                                                if (isDuplicate)
                                                {
                                                    continue; // 중복된 이메일은 무시
                                                }
                                                else
                                                {
                                                    _tbl_MAIL.Rows.Add(dt_row);
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }//using
                    return _tbl_MAIL;
                }
            }
            catch (OutOfMemoryException ex)
            {
                MessageBox.Show("The Excel file is too large to process due to insufficient system memory.\nPlease split the file and upload it again.", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
                
            }
            catch (Exception e)
            {
                Console.WriteLine("예외가 발생한 곳(line): {0}", e.StackTrace);
                XtraMessageBox.Show("Problem occurs when uploading Excel...!\0\0\0\0\0" + "\n\r" + e.Message.ToString() + "   ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return null;
               
            }
        }
     
         private object ExcelRead_PTN_HEAD_OVERSEAS(string strFilePath, DataTable _tbl_MAIL)
        {
            //===== 엑셀 문서 내용 추출
            IWorkbook workbook = null;
            ISheet sheet = null;
            string value = "";
            //string[,] GridARR;

            DataRow dt_row = null;


            try
            {
                using (FileStream fileStream = new FileStream(strFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    string extension = Path.GetExtension(strFilePath);

                    if (extension == ".xls" || extension == ".XLS")
                    {
                        workbook = new HSSFWorkbook(fileStream);
                    }
                    else if (extension == ".xlsx" || extension == ".XLSX")
                    {
                        workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(fileStream);
                    }
                    else
                    {
                        XtraMessageBox.Show("Only Excel files can be selected ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    }

                    string headerName = "";
                    int startRow  = 0;
                    int indexPTN  = -1;
                    int indexPIC  = -1;
                    int indexREP  = -1;
                    int indexMAIL = -1;
                    int sTotal = 1;


                    if (!string.IsNullOrEmpty(strFilePath))
                    {

                        sheet = workbook.GetSheetAt(0);

                        _tbl_MAIL.Clear();
                        // A 헤더에 해당하는 열의 인덱스 찾기
                        for (int row = 0; row <= 100; row++)
                        {
                            for (int col = 0; col <= 100; col++)
                            {
                                headerName = "";
                                IRow currentRow = sheet.GetRow(row);
                                // 공백 행인지 확인하고, 공백 행이라면 처리를 건너뜁니다.

                                if (currentRow != null)
                                {
                                    ICell cell = sheet.GetRow(row).GetCell(col);
                                    if (cell != null && cell.CellType == CellType.String)
                                    {
                                        headerName = cell.StringCellValue.ToString().ToUpper().Trim();
                                        if (headerName.ToUpper().Trim().Replace(" ", "") == "PARTNERNAME") indexPTN = col;
                                        if (headerName.ToUpper().Trim().Replace(" ", "") == "PERSONINCHARGE") indexPIC  = col;
                                        if (headerName.ToUpper().Trim().Replace(" ", "") == "REP")      indexREP  = col;
                                        if (headerName.ToUpper().Trim().Replace(" ", "") == "MAIL")    indexMAIL = col;
                                        startRow = row;
                                    }
                                }
                            }
                            if (indexMAIL > -1) break;
                        }

                        if (indexPTN < 0)
                        {
                            MessageBox.Show("첫번째 시트에 [ Partner Name ] 헤더가 존재 하지 않습니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                             return null;
                        }

                        if (indexPIC < 0)
                        {
                            MessageBox.Show("첫번째 시트에 [ Person In Charge ] 헤더가 존재 하지 않습니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return null;
                        }

                        if (indexREP < 0)
                        {
                            MessageBox.Show("첫번째 시트에 [ REP ] 헤더가 존재 하지 않습니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return null;
                        }

                        if (indexMAIL < 0)
                        {
                            MessageBox.Show("첫번째 시트에 [ MAIL ] 헤더가 존재 하지 않습니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return null;
                        }


                        //=====
                        if (!string.IsNullOrEmpty(strFilePath))
                        {
                            //===== Sheet 존재 여부 체크        
                            sheet = workbook.GetSheetAt(0);
                     
                            //===== 2번째 행까지 제목. 3번째 행부터 데이터 시작하는 경우 row=2.
                            for (int row = startRow + 1; row <= sheet.LastRowNum; row++)
                            {
                                if (sheet.GetRow(row) == null) continue;

                                dt_row = _tbl_MAIL.NewRow();
                                //if (sheet.GetRow(row).GetCell(0) == null) continue;
                                for (int col = 0; col <= sheet.GetRow(row).LastCellNum - 1; col++)
                                {
                                    value = "";
                                    if (sheet.GetRow(row) != null)
                                    {
                                        ICell cell = sheet.GetRow(row).GetCell(col);

                                        if (cell != null)
                                        {

                                            switch (cell.CellType)
                                            {
                                                case CellType.String:
                                                    value = cell.StringCellValue.Trim();
                                                    break;
                                                case CellType.Numeric:

                                                    if (DateUtil.IsCellDateFormatted(cell))
                                                    {
                                                        value = cell.DateCellValue.ToString("yyyy-MM-dd").Replace("'", ""); ;
                                                    }
                                                    else
                                                    {
                                                        value = cell.NumericCellValue.ToString(CultureInfo.InvariantCulture);
                                                    }
                                                    break;


                                                case CellType.Formula:
                                                    switch (cell.CachedFormulaResultType)
                                                    {
                                                        case CellType.String:
                                                            value = cell.StringCellValue.Trim();
                                                            break;
                                                        case CellType.Numeric:
                                                            //excel trigger is probably out-of-date
                                                            value = (cell.CellFormula == "TODAY()" ? DateTime.Today.ToOADate() : cell.NumericCellValue).ToString().Trim();
                                                            break;
                                                        case CellType.Error:
                                                            value = "#N/A";
                                                            break;
                                                    }
                                                    break;

                                                case CellType.Boolean:
                                                    value = cell.BooleanCellValue.ToString().Trim();
                                                    break;

                                                case CellType.Error:
                                                    value = "#N/A";
                                                    break;

                                                default:
                                                    value = cell.StringCellValue.ToUpper().Trim();
                                                    break;
                                            }//end switch
                                        }


                                        if (col == indexPTN)
                                        {
                                            dt_row["ptn_name"] = value.ToString().Trim();
                                        }
                                        else if (col == indexPIC)
                                        {
                                            dt_row["pic"] = value.ToString().Trim();
                                        }
                                        else if (col == indexREP)
                                        {
                                            dt_row["grRep"] = value.ToString().Trim().ToUpper();
                                            if (value.ToString().Trim().ToUpper() != "Y" && value.ToString().Trim().ToUpper() != "")
                                            {
                                                MessageBox.Show("[ REP ] 에 Y 또는 공백 외 데이터가 존재합니다. ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                return null;
                                            }
                                        }
                                        else if (col == indexMAIL)
                                        {

                                            bool isDuplicate = false;
                                            foreach (DataRow existingRow in _tbl_MAIL.Rows)
                                            {
                                                if (existingRow["email"].ToString().ToUpper().Trim() == value.ToString().ToUpper().Trim())
                                                {
                                                    isDuplicate = true;
                                                    break;
                                                }
                                            }

                                            if (isDuplicate)
                                            {
                                                continue; // 중복이면 아무 작업도 안 함
                                            }

                                            if (value.ToString().Trim().IndexOfAny(new char[] { ';', ',', ':' }) >= 0)
                                            {
                                                MessageBox.Show("[ Mail ]에 특수문자(;, :, ,)가 존재합니다.", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                return null;
                                            }

                                            if (!f_om_ptn_mail_group.get_PTN_Mail_STOPCHECK(value.ToString().Trim()))
                                            {
                                                dt_row["email"] = value.ToString().Trim();
                                            }

                                        }
                                    }
                                }

                                if (dt_row["email"].ToString().Trim() != "")
                                {
                                    dt_row["seq"] = sTotal++;
                                    _tbl_MAIL.Rows.Add(dt_row);
                                }
                            }
                        }
                    }//using
                    return _tbl_MAIL;
                }
            }
            catch (OutOfMemoryException ex)
            {
                MessageBox.Show("The Excel file is too large to process due to insufficient system memory.\nPlease split the file and upload it again.", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
                
            }
            catch (Exception e)
            {
                Console.WriteLine("예외가 발생한 곳(line): {0}", e.StackTrace);
                XtraMessageBox.Show("Problem occurs when uploading Excel...!\0\0\0\0\0" + "\n\r" + e.Message.ToString() + "   ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return null;
               
            }
        }

         private void btn_refresh_Click(object sender, EventArgs e)
         {
             SelectStopMail();
         }

         private void btn_sample_Click(object sender, EventArgs e)
         {
             try
                {
                    // 1. 프로그램 설치 폴더에 있는 샘플 엑셀 경로
                    string sourcePath = Path.Combine(Application.StartupPath, "Mail_Sample.xlsx");

                    // 2. 사용자 저장 위치 선택
                    using (SaveFileDialog saveDialog = new SaveFileDialog())
                    {
                        saveDialog.Title = "엑셀 샘플 저장";
                        saveDialog.Filter = "Excel 파일 (*.xlsx)|*.xlsx";
                        saveDialog.FileName = "Mail_Sample.xlsx";

                        if (saveDialog.ShowDialog() == DialogResult.OK)
                        {
                            // 3. 파일 복사
                            File.Copy(sourcePath, saveDialog.FileName, true);
                            MessageBox.Show("샘플 파일이 저장되었습니다.", "완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("파일 저장 중 오류가 발생했습니다:\n" + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
         }

    }
}