using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Diagnostics;
using NPOI.SS.UserModel;
using NPOI.HSSF.UserModel;
using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraGrid;
using DevExpress.XtraGrid.Export;
using DevExpress.XtraGrid.Columns;
using DevExpress.XtraPrinting;
using DevExpress.XtraPrinting.Export;

using System.Runtime.InteropServices;
using System.IO;
using System.Text;
using System.Net.Mail;
using System.Drawing;
using F_LOGIS_CODE.CommonA;
using OMS.SQL;
using DevExpress.XtraReports.UI;
using OMS.Report;
using F_LOGIS_CODE.SQL;
using DevExpress.XtraSplashScreen;
using DevExpress.XtraEditors.Repository;
using System.Collections.Generic;
using System.Linq;
using F_LOGIS_CODE.Form;
namespace OMS.Form
{
    public partial class frmForman_pop_gonggi : DevExpress.XtraEditors.XtraForm
    {
        DataTable _tbl_Member = new DataTable();
        string sDocument_Path = @"\\203.242.219.180\Document\notics\";   //=== New Network       
        string sDestFile = "";
        SqlDataReader dr_1, dr_2;
     

        public frmForman_pop_gonggi()
        {
            InitializeComponent();
            pop_notice_ID.Text    = Common.comVarUserID.ToString().Trim();
            pop_notice_write.Text = Common.comVarUser_K_Name.ToString().Trim();
            member_Checkbox.Checked = true;           
            CreateTable_Member();
            MemberUnit();
            member_Checkbox_CheckedChanged(member_Checkbox, EventArgs.Empty);
        }

        public frmForman_pop_gonggi(string sCode)
        {
            InitializeComponent();
            member_Checkbox.Checked = true;
            member_Checkbox_CheckedChanged(member_Checkbox, EventArgs.Empty);
            pop_notice_cmd.Enabled     = false;
            pop_notice_code.Text       = sCode;
            pop_notice_save.Enabled    = false;
            pop_notice_import.Enabled  = false;
            pop_notice_subject.Properties.ReadOnly = true;
            pop_notice_note.Properties.ReadOnly    = true;
       

            dr_1 = f_om_notics.get_GONGGI_Code(sCode.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    pop_notice_ID.Text       = dr_1["sUserID"].ToString().Trim();
                    pop_notice_write.Text    = dr_1["sWriter"].ToString().Trim();
                    pop_notice_import.Text   = dr_1["sPriority"].ToString().Trim();
                    pop_notice_filename.Text = dr_1["sFileName"].ToString().Trim();
                    pop_notice_subject.Text  = dr_1["sSubject"].ToString().Trim();
                    pop_notice_note.Text     = dr_1["sNote"].ToString().Trim();
                }
            }
            dr_1.Close();

            if (Common.comVarUserID.ToString().Trim() == pop_notice_ID.Text)
            {
                   pop_notice_delete.Visible = true;
            }
            
           
        }
        private void member_outCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_outCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "대리점")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
        }
        private DataTable CreateTable_Member()
        {
            _tbl_Member.Columns.Add("group_order", typeof(int));
            _tbl_Member.Columns.Add("gg_ID", typeof(string));
            _tbl_Member.Columns.Add("gg_Member", typeof(string));
            _tbl_Member.Columns.Add("gg_Team", typeof(string));
            _tbl_Member.Columns.Add("gg_Mail", typeof(string));
            _tbl_Member.Columns.Add("gg_Checked", typeof(bool));

            return _tbl_Member;
        }
        private void MemberUnit()
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr = null;

                Cursor.Current = Cursors.WaitCursor;
                Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                // 데이터 초기화
                _tbl_Member.Clear();
                Member_Grid.DataSource = null;
                Member_Grid.DataSource = _tbl_Member;

                // 데이터 가져오기
                dr = f_co_member.Get_Member("1"); 
                if (dr == null)
                {
                    Cursor.Current = Cursors.Default;
                    Application.DoEvents();
                    return;
                }

                if (dr.HasRows)
                {
                    while (dr.Read())
                    {
                        DataRow row = _tbl_Member.NewRow();
                        row["gg_ID"]      = dr["gg_ID"].ToString().Trim();
                        row["gg_Member"]  = dr["gg_Member"].ToString().Trim();
                        row["gg_Team"]    = dr["gg_Team"].ToString().Trim();
                        row["gg_Mail"]    = dr["gg_Email"].ToString().Trim();
                        row["gg_Checked"] = true;

                        _tbl_Member.Rows.Add(row);
                    }

                    // Grid 정렬
                    foreach (DataRow rowSort in _tbl_Member.Rows)
                    {
                        switch (rowSort["gg_Team"].ToString())
                        {
                            case "임원": rowSort["group_order"] = 0; break;
                            case "영업팀": rowSort["group_order"] = 1; break;
                            case "해외영업팀": rowSort["group_order"] = 2; break;
                            case "관리팀": rowSort["group_order"] = 3; break;
                            case "해운수출팀": rowSort["group_order"] = 4; break;
                            case "해운수입팀": rowSort["group_order"] = 5; break;
                            case "항공팀": rowSort["group_order"] = 6; break;
                            case "전산팀": rowSort["group_order"] = 7; break;
                            case "통관팀": rowSort["group_order"] = 8; break;
                            case "대리점": rowSort["group_order"] = 9; break;
                            default: rowSort["group_order"] = 99; break;
                        }
                    }

                    Member_Grid.DataSource = _tbl_Member;
                   
                }
                // 그룹핑 제거
                Member_View.ClearGrouping();

                // group_order로 정렬 (오름차순)
                Member_View.ClearSorting();
                Member_View.Columns["group_order"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;

                // gg_Team은 그냥 컬럼으로 보여줌
                Member_View.Columns["gg_Team"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;

                // group_order 컬럼 숨기기
                Member_View.Columns["group_order"].Visible = false;



                // 8. 리더 닫기
                dr.Close();

               
            }
            catch
            {
                // 예외 발생 시 로딩 창 닫기
            }
            finally
            {
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default;
                Application.DoEvents();
            }
        }
    /*    private void member_Checkbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_Checkbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
            }
        }*/
        private void member_Checkbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_Checkbox.Checked;

            // 하위 팀별 체크박스 상태 변경
            member_OverseaCheckbox.Checked  = isChecked;
            member_businessCheckbox.Checked = isChecked;
            member_manageCheckbox.Checked   = isChecked;
            member_airCheckbox.Checked      = isChecked;
            member_seainCheckbox.Checked    = isChecked;
            member_seaoutCheckbox.Checked   = isChecked;
            member_ccCheckbox.Checked       = isChecked;
            member_itCheckbox.Checked       = isChecked;
            member_exCheckbox.Checked       = isChecked;
            member_outCheckbox.Checked      = isChecked;
            // 전체 그리드에도 직접 반영
            for (int i = 0; i < Member_View.RowCount; i++)
            {
                Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
            }
        }
        private void UpdateMasterCheckbox()
        {
            if (member_OverseaCheckbox.Checked &&
                member_businessCheckbox.Checked &&
                member_manageCheckbox.Checked &&
                member_airCheckbox.Checked &&
                member_seainCheckbox.Checked &&
                member_seaoutCheckbox.Checked &&
                member_ccCheckbox.Checked&&
                member_exCheckbox.Checked&&
                member_itCheckbox.Checked)
            {
                member_Checkbox.Checked = true;
            }
            else
            {
                member_Checkbox.Checked = false;
            }
        }
        private void pop_notice_save_Click(object sender, EventArgs e)
        {
            string ranDate   = "";
            string sdeft     = "";
            string sResult   = "";

            string sUserID   = pop_notice_ID.Text.Trim().Replace("'", "");
            string sWriter   = pop_notice_write.Text.Trim().Replace("'", "");
            string sPriority = pop_notice_import.Text.Trim().Replace("'", "");
            string sSubject  = pop_notice_subject.Text.Trim().Replace("'", "");
            string sNote     = pop_notice_note.Text.Trim().Replace("'", "");



            if (member_OverseaCheckbox.Checked)
            {
                sdeft = sdeft + "0";  //해외영업팀
            }
            if (member_businessCheckbox.Checked)
            {
                sdeft = sdeft + "1"; // 영업팀
            }
            if (member_seainCheckbox.Checked)
            { 
                sdeft = sdeft + "2"; // 해운수입팀
            }
            if (member_manageCheckbox.Checked) 
            {
                sdeft = sdeft + "3"; // 관리팀
            }
            if (member_airCheckbox.Checked)
            {
                sdeft = sdeft + "4"; // 항공팀
            }
            if (member_ccCheckbox.Checked)
            {
                sdeft = sdeft + "5"; // 통관팀
            }
            if (member_seaoutCheckbox.Checked)
            {
                sdeft = sdeft + "6"; // 해운수출팀
            }
            if (member_itCheckbox.Checked)
            {
                sdeft = sdeft + "7";  // 전산팀
            }
            if (member_exCheckbox.Checked)
            {
                sdeft = sdeft + "8"; // 임원
            }
            if (member_outCheckbox.Checked)
            {
                sdeft = sdeft + "9"; // 대리점
            }

          
            if (sUserID == "" && sWriter == "")
            {
                XtraMessageBox.Show("등록자 정보 오류...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (sSubject == "") {
                XtraMessageBox.Show("제목을 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (sNote == "")
            {
                XtraMessageBox.Show("내용을 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                ranDate = DateTime.Now.ToString("yyyyMMddHHmmss");

                if (sDestFile != "")
                {
                    File.Copy(sDestFile, sDocument_Path + ranDate + "_" + pop_notice_filename.Text.Trim(), true);
                    sDestFile = "";
                    sResult = f_om_notics.save_FORMAN_Notics("G", sUserID, sWriter, sPriority, sSubject, sNote, ranDate + "_" + pop_notice_filename.Text.Trim(), ranDate, sdeft);

                }
                else
                {
                    sResult = f_om_notics.save_FORMAN_Notics("G", sUserID, sWriter, sPriority, sSubject, sNote, "", ranDate, sdeft);

                }


            }
            catch
            {
                XtraMessageBox.Show("저장 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (sResult != "")
            {
               // System.Net.Sockets.TcpClient tcpClient = F_LOGIS_CODE.CommonA.Common.client.GetTcpClient(); // 내부에 접근하는 메서드 필요
               // 
               // var localEndPoint = tcpClient.Client.LocalEndPoint as System.Net.IPEndPoint;
               // var remoteEndPoint = tcpClient.Client.RemoteEndPoint as System.Net.IPEndPoint;
               // 
               // Console.WriteLine("내 IP: " + localEndPoint.Address);
               // Console.WriteLine("내 포트: " + localEndPoint.Port);
               // 
               // Console.WriteLine("서버 IP: " + remoteEndPoint.Address);
               // Console.WriteLine("서버 포트: " + remoteEndPoint.Port);
                F_LOGIS_CODE.CommonA.Common.client.SendMessage(sResult);
               
                XtraMessageBox.Show("저장 완료...!   ", "[ SAVE ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();

                //메일 생성 
                if(chk_mailmake.Checked){
                    try
                    {
                           //===== 아웃룩 실행중 : 1,3         실행중이 아님 : 0,2  ===== 오피스 버전에 따라 다름
                           if (Process.GetProcessesByName("OUTLOOK").Count().Equals(0) || Process.GetProcessesByName("OUTLOOK").Count().Equals(2))
                           {
                               Process.Start("outlook.exe");
                           
                               XtraMessageBox.Show("Outlook Start....  ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                           }

                           MailMake(ranDate);
                    }catch{

                    }
                }
                //frmPush.ShowPush(sResult);
            }
            else
            {
                XtraMessageBox.Show("저장 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            return;
        }


        private void pop_notice_cmd_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "Excel File|*.xls;*.xlsx|Word File|*.doc;*.docx|HWP File|*.hwp|PDF File|*.pdf|JPG File|*.jpg|GIF File|*.gif|BMP File|*.bmp|PNG File|*.png|All Files|*.*";
                sDestFile = "";
                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    // pop_notice_filename.Text = _fileDialog.FileName;
                    sDestFile = _fileDialog.FileName;
                    pop_notice_filename.Text = _fileDialog.SafeFileName;
                }
            }
            catch
            {

            }

            return;

        }

        private void pop_notice_delete_Click(object sender, EventArgs e)
        {
            try
            {
                string sResult = "";
                DialogResult result = MessageBox.Show("정말 삭제하시겠습니까?", "삭제 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.Yes)
                {
                    sResult = f_om_notics.delete_FORMAN_Notics(pop_notice_code.Text.Trim());
                    this.Close();
                }
                else
                {
                    XtraMessageBox.Show("삭제 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                } 
            }
            catch
            {

            }
           
        }

        private void pop_notice_filename_Click(object sender, EventArgs e)
        {
            if (File.Exists(sDocument_Path + pop_notice_filename.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Path + pop_notice_filename.Text);
            }
        }

        private void pop_notice_filename_MouseHover(object sender, EventArgs e)
        {
            pop_notice_filename.Cursor = Cursors.Hand;
            pop_notice_filename.ForeColor = Color.Maroon; 
        }

        private void pop_notice_filename_MouseLeave(object sender, EventArgs e)
        {
            pop_notice_filename.Cursor = Cursors.Default;
            pop_notice_filename.ForeColor = Color.Black;
        }

        private void member_OverseaCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_OverseaCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "해외영업팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
       
        }
        private void member_businessCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_businessCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "영업팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
     
        }
        private void member_manageCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_manageCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "관리팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
 
        }
        private void member_airCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_airCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "항공팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
 
        }
        private void member_seainCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_seainCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "해운수입팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }

        }
        private void member_seaoutCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_seaoutCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "해운수출팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
       
        }
        private void member_ccCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_ccCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "통관팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }
  
        }
        private void member_itCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_itCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "전산팀")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }

        }
        private void member_exCheckbox_CheckedChanged(object sender, EventArgs e)
        {
            bool isChecked = member_exCheckbox.Checked;

            for (int i = 0; i < Member_View.RowCount; i++)
            {
                object teamObj = Member_View.GetRowCellValue(i, "gg_Team");
                string teamName = "";

                if (teamObj != null)
                {
                    teamName = teamObj.ToString().Trim();
                }

                if (teamName == "임원")
                {
                    Member_View.SetRowCellValue(i, "gg_Checked", isChecked);
                }
            }

        }

        private void bt_test_Click(object sender, EventArgs e)
        {
            string sCode = "";
            
            // 메시지만 넘기면 됨 — 내부에서 애니메이션, 위치, 자동닫기 처리
            frmPush.ShowPush(sCode);
        }

     
         private void MailMake(string ranStr)
        {
            DataTable dt_1 = new DataTable();
            List<string> reciveList = new List<string>();

            string wName     = "";
            string wPosition = "";
            string wTeam     = "";
            string wMail     = "";
            string wMobile   = "";
            string wTel      = "";

            dt_1 = f_co_user.Get_USER_Full(Common.comVarUserID);
            if (dt_1.Rows.Count > 0)
            {
                wName     = dt_1.Rows[0]["user_kname"].ToString().Trim();
                wPosition = dt_1.Rows[0]["position_name"].ToString().Trim();
                wMail     = dt_1.Rows[0]["email"].ToString().Trim();
                wMobile   = dt_1.Rows[0]["mobile"].ToString().Trim();
                wTel      = dt_1.Rows[0]["tel"].ToString().Trim();
                wTeam     = dt_1.Rows[0]["dept_name"].ToString().Trim();
            }
            else
            {
            }

        
          // 보내는사람 
          Microsoft.Office.Interop.Outlook.Application outApp = Marshal.GetActiveObject("Outlook.Application") as Microsoft.Office.Interop.Outlook.Application;
          Microsoft.Office.Interop.Outlook.MailItem mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outApp.CreateItem(Microsoft.Office.Interop.Outlook.OlItemType.olMailItem);

          Microsoft.Office.Interop.Outlook.Accounts accounts = outApp.Session.Accounts;
          foreach (Microsoft.Office.Interop.Outlook.Account account in accounts)
          {
              if (account.SmtpAddress.Equals(wMail, StringComparison.OrdinalIgnoreCase))
              {
                  mailItem.SendUsingAccount = account;
                  break;
              }
          }
          
          // 받는 사람
          reciveList.Clear();
          for (int i = 0; i < Member_View.RowCount; i++)
          {
              bool isChecked = false;

              object value = Member_View.GetRowCellValue(i, "gg_Checked");
              if (value != null && value != DBNull.Value)
              {
                  isChecked = Convert.ToBoolean(value);
              }

              if (isChecked)
              {
                  reciveList.Add(Member_View.GetRowCellValue(i, "gg_Mail").ToString().Trim());
              }
          }

           mailItem.To = string.Join(";", reciveList);
           mailItem.Subject = pop_notice_subject.Text;
           mailItem.HTMLBody = MailContent(wName, wPosition, wMail, wMobile, wTel, wTeam);

           // 첨부파일
           if (File.Exists(sDocument_Path + ranStr + "_" + pop_notice_filename.Text))
           {
               mailItem.Attachments.Add(sDocument_Path + ranStr + "_" + pop_notice_filename.Text, Microsoft.Office.Interop.Outlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
           }
           
           mailItem.Display(false); // true 는 하나씩 진행됨 
          

        }


         private string MailContent(string wName, string wPosition, string wMail, string wMobile, string wTel, string wTeam)
         {
             string sOutlook_Body = "";
             //===== 메일 내용
             sOutlook_Body = "<font size=2 face=Tahoma>";


             sOutlook_Body = sOutlook_Body + pop_notice_note.Text.Replace("\n", "<br/>").Replace("'", "''");

             sOutlook_Body = sOutlook_Body + "";

             sOutlook_Body = sOutlook_Body + "<br>";
            

             //===== Body과 맺음말 사이 띄우기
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
                                      <div style='font-size:14px; font-weight:bold; color:#000;'>
                                        " + wName + @" 
                                        <span style='font-weight:normal;'> | " + wPosition + @" | " + wTeam + @"</span>
                                      </div>
                                      <div style='margin-top:4px; font-size:13px; font-weight:bold;'>(주)포맨해운항공</div>
                                      <div style='margin-top:2px; font-size:12px; font-weight:bold;'>
                                        NVOCC, FMC, AEO 인증 
                                        <span style='font-weight:bold;'>(WCA ID : 59628 / JC Transnet : 152080)</span>
                                      </div>
                                      <div style='margin-top:6px; font-size:12px;'>
                                        서울특별시 성동구 성수일로 77, 서울숲IT밸리 1201호
                                      </div>
                                      <div style='margin-top:6px; font-size:12px;'>
                                        <strong>휴대</strong> " + wMobile + @" &nbsp;&nbsp;
                                        <strong>전화</strong> " + wTel + @" &nbsp;&nbsp;
                                        <strong>팩스</strong> 02-775-9660 &nbsp;&nbsp;
                                        <strong>이메일</strong> <a href='mailto:" + wMail + @"' style='color:#005bac; text-decoration:none;'>" + wMail + @"</a>
                                      </div>
                                    </td>
                                  </tr>
                                </table>

                                <br/><hr style='border:none; border-top:1px solid #ccc;'><br/>

                                <p style='font-size:12px; color:#666; font-family:Arial, sans-serif; line-height:1.6;'>
                                  포맨해운항공은 건전하고 윤리적인 기업 문화를 확립하기 위해 노력하고 있습니다.<br/>
                                  당사는 모든 이해관계자로부터의 부정 청탁을 단호히 거절하며, 리베이트나 사례금 등 어떠한 형태의 부당한 이익도 일체 수수하지 않습니다.<br/>
                                  만약 저희 회사와의 거래 과정에서 공정성을 해치는 위반 행위를 발견하셨다면,<br/>
                                  관할 수사기관 또는 공정거래위원회에 신고해주시고, 저희에게도 아래 번호로 알려주시기 바랍니다.<br/>
                                  ☎ 02-3708-1001<br/>
                                  감사합니다.
                                </p>
                                <br/><br/>";




             sOutlook_Body = sOutlook_Body + "</font>";

             return sOutlook_Body;
         }

       


    }
}