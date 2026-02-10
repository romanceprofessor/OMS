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
using F_LOGIS_CODE.CommonA;
using OMS.SQL;
using System.Data.SqlClient;
using F_LOGIS_CODE.SQL;
using System.IO;

using OMS.Report;
using OMS;

using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraReports.UI;
using DevExpress.XtraSplashScreen;
using OMS.Properties;
using F_LOGIS_CODE.Form;

using System.Net.Mail;

using System.Diagnostics;
using OMS.Form;

namespace OMS.Form
{
    public partial class frmForman_pop_rest : DevExpress.XtraEditors.XtraForm
    {
        SqlDataReader dr_1, dr_2;

        public frmForman_pop_rest()
        {
            InitializeComponent();
            string imgCnt;
            string dept_id;
            string ranDate = DateTime.Now.ToString("yyyy-MM-dd");
            pop_rest_date1.Text = ranDate;
            pop_rest_date2.Text = ranDate;
            pop_rest_date1.EditValueChanged += pop_rest_date1_EditValueChanged;
            pop_rest_date2.EditValueChanged += pop_rest_date2_EditValueChanged;
            pop_rest_time_txt.Visible = false;
            pop_rest_time.Visible     = false;

            pop_rest_ID.Text       = Common.comVarUserID.ToString().Trim();
            pop_rest_name.Text     = Common.comVarUser_K_Name.ToString().Trim();

            pop_rest_subject.Text = "[ 연차 ] " + Common.comVarUser_K_Name.ToString().Trim();

            string startDay = "";
             dr_1 = f_co_user.get_USER(Common.comVarUserID);

                if (dr_1 == null)  return;
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        startDay = Common.convert_8_DateTime(dr_1["w_dt"].ToString().Trim().Replace(",", ""));
                        // 현재 날짜를 가져옵니다
                        DateTime currentDate = DateTime.Now;
                        DateTime startDate; // 선언
                        bool isValidDate = DateTime.TryParseExact(startDay, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out startDate);

                        TimeSpan difference = currentDate - startDate;
                        if (difference.TotalDays >= 365)
                        {
                        }
                        else
                        {
                            txt_warning.Visible = true;
                        }
                    }
                    
                }
                       
        }

        public frmForman_pop_rest(string sCode)
        {
            InitializeComponent();

            pop_rest_code.Text = sCode;
            pop_rest_type.Enabled  = false;
            pop_rest_cnt.Enabled   = false;
            pop_rest_time.Enabled  = false;
            pop_rest_date1.Enabled = false;
            pop_rest_date2.Enabled = false;
            pop_rest_subject.Properties.ReadOnly = true;

            dr_1 = f_om_notics.get_GONGGI_Code(sCode.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    pop_rest_ID.Text      = dr_1["sUserID"].ToString().Trim();
                    pop_rest_name.Text    = dr_1["sWriter"].ToString().Trim();
                    pop_rest_type.Text    = dr_1["sPriority"].ToString().Trim();
                    pop_rest_cnt.Text     = dr_1["sOffCnt"].ToString().Trim();
                    pop_rest_time.Text    = dr_1["sOffTime"].ToString().Trim();
                    pop_rest_date1.Text   = dr_1["sStartDate"].ToString().Trim();
                    pop_rest_date2.Text   = dr_1["sEndDate"].ToString().Trim();
                    pop_rest_subject.Text = dr_1["sSubject"].ToString().Trim();

                    if (dr_1["sCEOsign"].ToString().Trim() == "1")
                    {
                        btn_sine.Image = Properties.Resources.sign;
                        pop_rest_delete.Enabled = false;
                    }

                }
            }
            dr_1.Close();

            pop_rest_save.Enabled = false;
            if (Common.comVarUserID.ToString().Trim() == pop_rest_ID.Text)
            {
                pop_rest_delete.Visible = true;
            }


            if ( (Common.comVarUserID == "SMS" || Common.comVarUserID == "DEV" || Common.comVarUserID == "LYS" || Common.comVarUserID == "PJK")) 
            {
                btn_sine.Enabled = true;

            }

            string startDay = "";
            dr_1 = f_co_user.get_USER(Common.comVarUserID);

            if (dr_1 == null) return;
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    startDay = Common.convert_8_DateTime(dr_1["w_dt"].ToString().Trim().Replace(",", ""));
                    // 현재 날짜를 가져옵니다
                    DateTime currentDate = DateTime.Now;
                    DateTime startDate; // 선언
                    bool isValidDate = DateTime.TryParseExact(startDay, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out startDate);

                    TimeSpan difference = currentDate - startDate;
                    if (difference.TotalDays >= 365)
                    {
                    }
                    else
                    {
                        txt_warning.Visible = true;
                    }
                }

            }

            


        }

        private void pop_rest_date1_EditValueChanged(object sender, EventArgs e)
        {
            if (pop_rest_date1.EditValue != null)
            {
                DateTime date1 = Convert.ToDateTime(pop_rest_date1.EditValue);

                // date2의 최소 선택 가능 날짜를 date1으로 제한
                pop_rest_date2.Properties.MinValue = date1;

                // ===== 추가: 반차/반반차인 경우 date2를 date1과 같은 날짜로 고정 =====
                if (pop_rest_type.SelectedItem != null)
                {
                    string restType = pop_rest_type.SelectedItem.ToString().Trim();

                    if (restType == "반차" || restType == "반반차")
                    {
                        // 반차/반반차는 무조건 date1과 같은 날짜
                        pop_rest_date2.EditValue = date1;
                    }
                    else
                    {
                        // 연차/외근/출장: date2가 date1보다 빠른 경우에만 date1로 변경
                        if (pop_rest_date2.EditValue != null)
                        {
                            DateTime date2 = Convert.ToDateTime(pop_rest_date2.EditValue);
                            if (date2 < date1)
                            {
                                pop_rest_date2.EditValue = date1;
                            }
                        }
                        else
                        {
                            // date2가 비어있으면 date1로 설정
                            pop_rest_date2.EditValue = date1;
                        }
                    }
                }
                else
                {
                    // 유형이 선택되지 않은 경우 기본 동작
                    if (pop_rest_date2.EditValue != null)
                    {
                        DateTime date2 = Convert.ToDateTime(pop_rest_date2.EditValue);
                        if (date2 < date1)
                        {
                            pop_rest_date2.EditValue = date1;
                        }
                    }
                    else
                    {
                        pop_rest_date2.EditValue = date1;
                    }
                }

                // 연차인 경우에만 일수 자동 계산
                if (pop_rest_type.SelectedItem != null && pop_rest_type.SelectedItem.ToString().Trim() == "연차")
                {
                    CalculateRestDays();
                }
            }
        }
        private void pop_rest_date2_EditValueChanged(object sender, EventArgs e)
        {
            // 일수 자동 계산
            if (pop_rest_type.SelectedItem.ToString().Trim() == "연차")
            {
                CalculateRestDays();
            }
            
        }

        // ===== 연차 일수 자동 계산 =====
        private void CalculateRestDays()
        {
            if (pop_rest_date1.EditValue != null && pop_rest_date2.EditValue != null)
            {
                DateTime date1 = Convert.ToDateTime(pop_rest_date1.EditValue);
                DateTime date2 = Convert.ToDateTime(pop_rest_date2.EditValue);

                // 일수 계산 (시작일과 종료일 포함)
                int days = (date2 - date1).Days + 1;

                // 콤보박스에 일수 설정
                pop_rest_cnt.EditValue = days;

                // 또는 콤보박스가 문자열 타입이라면:
                // pop_rest_cnt.EditValue = days.ToString();
            }
        }
        private void pop_rest_type_SelectedIndexChanged(object sender, EventArgs e)
        {
            string selectedText = pop_rest_type.SelectedItem.ToString();

            if (selectedText.Trim() == "연차")
            {
                pop_rest_time.Properties.Items.Clear();
                pop_rest_time.Text = "";
                pop_rest_cnt.Text = "1";
                pop_rest_cnt.Enabled = true;
                pop_rest_time_txt.Visible = false;
                pop_rest_time.Visible = false;
                pop_rest_subject.Text = "[ " + selectedText.Trim() + " ] " + Common.comVarUser_K_Name.ToString().Trim();

                // date2 수정 가능
                pop_rest_date2.Properties.ReadOnly = false;
                pop_rest_date2.Properties.Buttons[0].Enabled = true;
            }
            else if (selectedText.Trim() == "반차")
            {
                pop_rest_time.Properties.Items.Clear();
                pop_rest_time.Properties.Items.Add("오전(09:00 ~14:00)");
                pop_rest_time.Properties.Items.Add("오후(14:00 ~18:00)");
                pop_rest_time.SelectedIndex = 0;
                pop_rest_cnt.Text = "0.5";
                pop_rest_cnt.Enabled = false;
                pop_rest_time_txt.Visible = true;
                pop_rest_time.Visible = true;
                pop_rest_subject.Text = "[ " + selectedText.Trim() + " ] " + Common.comVarUser_K_Name.ToString().Trim();

                // date2를 date1과 같은 날짜로 고정
                if (pop_rest_date1.EditValue != null)
                {
                    pop_rest_date2.EditValue = pop_rest_date1.EditValue;
                }
                pop_rest_date2.Properties.ReadOnly = true;
                pop_rest_date2.Properties.Buttons[0].Enabled = false;
            }
            else if (selectedText.Trim() == "반반차")
            {
                pop_rest_time.Properties.Items.Clear();
                pop_rest_time.Properties.Items.Add("09:00 ~ 11:00");
                pop_rest_time.Properties.Items.Add("11:00 ~ 14:00");
                pop_rest_time.Properties.Items.Add("14:00 ~ 16:00");
                pop_rest_time.Properties.Items.Add("16:00 ~ 18:00");
                pop_rest_time.SelectedIndex = 0;

                pop_rest_cnt.Text = "0.25";
                pop_rest_cnt.Enabled = false;
                pop_rest_time_txt.Visible = true;
                pop_rest_time.Visible = true;
                pop_rest_subject.Text = "[ " + selectedText.Trim() + " ] " + Common.comVarUser_K_Name.ToString().Trim();

                // date2를 date1과 같은 날짜로 고정
                if (pop_rest_date1.EditValue != null)
                {
                    pop_rest_date2.EditValue = pop_rest_date1.EditValue;
                }
                pop_rest_date2.Properties.ReadOnly = true;
                pop_rest_date2.Properties.Buttons[0].Enabled = false;
            }
            else if (selectedText.Trim() == "외근")
            {
                pop_rest_time.Properties.Items.Clear();
                pop_rest_cnt.Text = "0";
                pop_rest_cnt.Enabled = true;
                pop_rest_time.Visible = true;
                pop_rest_time_txt.Visible = false;
                pop_rest_time.Visible = false;
                pop_rest_subject.Text = "[ " + selectedText.Trim() + " ] " + Common.comVarUser_K_Name.ToString().Trim();

                // date2 수정 가능
                pop_rest_date2.Properties.ReadOnly = false;
                pop_rest_date2.Properties.Buttons[0].Enabled = true;
            }
            else if (selectedText.Trim() == "출장")
            {
                pop_rest_time.Properties.Items.Clear();
                pop_rest_cnt.Text = "1";
                pop_rest_cnt.Enabled = true;
                pop_rest_time.Visible = true;
                pop_rest_time_txt.Visible = false;
                pop_rest_time.Visible = false;
                pop_rest_subject.Text = "[ " + selectedText.Trim() + " ] " + Common.comVarUser_K_Name.ToString().Trim();

                // date2 수정 가능
                pop_rest_date2.Properties.ReadOnly = false;
                pop_rest_date2.Properties.Buttons[0].Enabled = true;
            }
        }

        private void pop_rest_save_Click(object sender, EventArgs e)
        {
            string sResult    = "";
            string sUserID    = pop_rest_ID.Text.Trim().Replace("'", "");
            string sWriter    = pop_rest_name.Text.Trim().Replace("'", "");
            string sSign      = "0";
            string sType      = pop_rest_type.Text.Trim().Replace("'", "");
            string sCnt       = pop_rest_cnt.Text.Trim().Replace("'", "");
            string sTime      = pop_rest_time.Text.Trim().Replace("'", "");
            string sStartDate = pop_rest_date1.Text.Trim().Replace("'", "");
            string sEndDate   = pop_rest_date2.Text.Trim().Replace("'", "");
            string sNote      = pop_rest_subject.Text.Trim().Replace("'", "");


            if (sUserID == "" && sWriter == "")
            {
                XtraMessageBox.Show("등록자 정보 오류...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (sNote == "")
            {
                XtraMessageBox.Show("내용을 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (sType=="반차")
                {
                    if (sCnt != "0.5")
                    {
                        XtraMessageBox.Show(" [일 수]를 정확하게 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                else if (sType == "반반차")
                {
                    if (sCnt != "0.25")
                    {
                        XtraMessageBox.Show(" [일 수]를 정확하게 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }
                else if (sType == "연차")
                {
                    // 문자열을 DateTime으로 변환
                    DateTime startDate = DateTime.Parse(sStartDate);
                    DateTime endDate = DateTime.Parse(sEndDate);

                    // 두 날짜 차이를 계산
                    TimeSpan dateDifference = endDate - startDate;
                    int daysDifference = dateDifference.Days+1;

                    if (daysDifference.ToString().Trim() != sCnt)
                    {
                        XtraMessageBox.Show(" [일 수]를 정확하게 입력해주세요...!   ", "[ 경고 ]", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                }

              
            }
            catch (FormatException)
            {
               // Console.WriteLine("입력된 날짜 형식이 올바르지 않습니다.");
            }

            try
            {
                // 문자열을 DateTime으로 변환
                DateTime startDate = DateTime.Parse(sStartDate);
                DateTime endDate   = DateTime.Parse(sEndDate);

                // 시작 날짜가 종료 날짜보다 뒤에 있는 경우
                if (startDate > endDate)
                {
                    MessageBox.Show("시작 날짜는 종료 날짜보다 앞서야 합니다.");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("날짜 형식이 올바르지 않습니다: " + ex.Message);
            }
            try
            {
                using (SqlDataReader dr = f_om_notics.check_FORMAN_Rest(sUserID, sStartDate, sEndDate))
                {
                    if (dr != null && dr.HasRows) // 겹치는 기록이 있으면
                    {
                        DialogResult result = XtraMessageBox.Show(
                            "이미 신청한 연차와 날짜가 겹칩니다.\n계속 저장하시겠습니까?",
                            "[ 경고 ]",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Warning
                        );

                        if (result == DialogResult.No)
                        {
                            return; // 저장 중단
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                XtraMessageBox.Show("저장 취소: " + ex.Message,
                    "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                string ranDate = DateTime.Now.ToString("yyyyMMddHHmmss");

                sResult = f_om_notics.save_FORMAN_Rest("O", sWriter, sUserID, sType, sCnt, sTime, sStartDate, sEndDate, sNote, sSign, ranDate);


            }
            catch
            {
                XtraMessageBox.Show("저장 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (sResult == "SAVE")
            {
                XtraMessageBox.Show("저장 완료...!   ", "[ SAVE ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                this.Close();
            }
            else
            {
                XtraMessageBox.Show("저장 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            return;
        }

        private void pop_rest_delete_Click(object sender, EventArgs e)
        {
            try
            {
                string sResult = "";
                DialogResult result = MessageBox.Show("정말 삭제하시겠습니까?", "삭제 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.Yes)
                {
                    sResult = f_om_notics.delete_FORMAN_Notics(pop_rest_code.Text.Trim());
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

        private void btn_sine_Click(object sender, EventArgs e)
        {
            string imgCHK = "승인";
            string imgCnt = "1";
            try
            {
                if (btn_sine.Image != null)
                {
                    imgCHK = "반려";
                    imgCnt = "0";
                }
                else
                {
                    imgCHK = "승인";
                    imgCnt = "1";
                   
                }

                string sResult = "";
                DialogResult result = MessageBox.Show(imgCHK+" 하시겠습니까?", imgCHK+" 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.Yes)
                {
                    sResult = f_om_notics.update_FORMAN_Sign(pop_rest_code.Text.Trim(), imgCnt);
                    this.Close();
                }
                else
                {
                    XtraMessageBox.Show(imgCHK + " 실패...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch
            {

            }
        }
        private void print_Click(object sender, EventArgs e)
        {
            make_rest_Print_PDF("1");
            
        }
        private void make_rest_Print_PDF(string sFlag)
        {
            //=====
            int iCount = 0;
            string sLineFeed = "";
           
            //=====
            string sCode, sCode_Name, sBuying, sSelling, sUnit, sB_Currency, sS_Currency;
            string s_OCF_B_Disp_Hap, s_OCF_S_Disp_Hap, s_Trucking_B_Disp_Hap, s_Trucking_S_Disp_Hap;
            string sTemp = null;
            string sStartDate = pop_rest_date1.Text.Trim().Replace("'", "");
            string sEndDate = pop_rest_date2.Text.Trim().Replace("'", "");
            string sType = pop_rest_type.Text.Trim().Replace("'", "");
            string sTime = pop_rest_time.Text.Trim().Replace("'", "");
            DateTime startDate = DateTime.Parse(sStartDate);
            DateTime endDate = DateTime.Parse(sEndDate);

            // 두 날짜 차이를 계산
            TimeSpan dateDifference = endDate - startDate;
            int daysDifference = dateDifference.Days + 1;

            //=====
            FormanRestReport rp = new FormanRestReport();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====
            if (pop_rest_date1.Text == pop_rest_date2.Text)
            {
                if (pop_rest_type.Text == "연차")
                {
                     rp.xr_pol_name.Text = "1일";
                }
                else if (pop_rest_type.Text == "반차")
                {
                    rp.xr_pol_name.Text = "0.5일 " + pop_rest_time.Text  ;
                }
                else if (pop_rest_type.Text == "반반차")
                {
                    rp.xr_pol_name.Text = "0.25일 ( " + pop_rest_time.Text + " )";
                }
                rp.xr_pol_date.Text = pop_rest_date1.Text;
                
            }else{
                rp.xr_pol_date.Text = pop_rest_date1.Text + " - " + pop_rest_date2.Text;
                rp.xr_pol_name.Text = daysDifference + "일";
            }
            
            dr_1= f_om_notics.select_d_rest(pop_rest_name.Text);
            dr_2 = f_om_notics.select_p_rest(pop_rest_name.Text);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    string dept_id = dr_1["dept_name"].ToString().Trim();
                    
                    // 로직 처리
                    rp.xrLabel9.Text =  dept_id;
                    
                    if (btn_sine.Image == null)
                    {
                        rp.ceo_check.Text = "";
                        rp.Management_Check.Text = "";
                        rp.team_check.Text = "";
                    }
                    
                }
            }
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    
                    string position_id = dr_2["position_name"].ToString().Trim();// 안전하게 접근
                    // 로직 처리
                    rp.xrLabel10.Text = position_id;
                   
                }
            }

            rp.xrLabel11.Text = pop_rest_name.Text;
            rp.ShowPreview();
        }

  
 
    }
}