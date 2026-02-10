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
using F_LOGIS_CODE.Form;


namespace OMS.Form
{

    public partial class frmForman : DevExpress.XtraEditors.XtraForm
    {
        
        //=====
        DataTable _tbl_GongGI      = new DataTable();
        DataTable _tbl_Rest        = new DataTable();
        DataTable _tbl_Post        = new DataTable();
        DataTable _tbl_OFF         = new DataTable();
        DataTable _tbl_Report      = new DataTable();
        DataTable _tbl_Performance = new DataTable();
        DataTable _tbl_NOMI        = new DataTable();
        DataTable _tbl_AIR         = new DataTable();
        DataTable _tbl_FREE        = new DataTable();
        DataTable _tbl_IB          = new DataTable();
        DataTable _tbl_Msg         = new DataTable();
        public frmForman()
        {
            InitializeComponent();
            cbyear.Properties.Items.Clear();
            int pm_currentMonth = DateTime.Now.Month;
            cbmonth.SelectedIndex = pm_currentMonth - 1;
            int pm_currentYear = DateTime.Now.Year;
            int startYear = pm_currentYear - 5;
            for (int year = startYear; year <= pm_currentYear; year++)
            {
                cbyear.Properties.Items.Add(year);
            }
            cbyear.EditValue = pm_currentYear;
            
            dateEdit1.DateTime     = DateTime.Today;
            dateEdit2.DateTime     = DateTime.Today;
            dateEdit3.DateTime     = DateTime.Today;
            dateEdit4.DateTime     = DateTime.Today;
            dateEdit9.DateTime = DateTime.Today;
            dateEdit10.DateTime = DateTime.Today;                       
            dateEdit7.DateTime     = DateTime.Today;
            dateEdit8.DateTime     = DateTime.Today;
            lst_M_Date.SelectedIndex = -1;
            cost_1.TextChanged    += textBox_TextChanged;
            f_cost1.TextChanged   += textBox_TextChanged;
            Draft_pay.TextChanged += textBox_TextChanged;

            cost10.TextChanged    += textBox_TextChanged;
            cost9.TextChanged     += textBox_TextChanged;
            cost6.TextChanged     += textBox_TextChanged;
            cost8.TextChanged     += textBox_TextChanged;
            cost5.TextChanged     += textBox_TextChanged;
            cost7.TextChanged     += textBox_TextChanged;
            cost4.TextChanged     += textBox_TextChanged;
            cost3.TextChanged     += textBox_TextChanged;
            cost2.TextChanged     += textBox_TextChanged;
            cost1.TextChanged     += textBox_TextChanged;
            exchange.Leave        += textBox_Leave;
            tt_kcost2.Leave       += textBox_Leave;
            Draft_pay.Leave       += textBox_Leave;

            cost_1.Leave          += textBox_Leave;
            cost1.Leave           += textBox_Leave;
            cost2.Leave           += textBox_Leave;
            cost3.Leave           += textBox_Leave;
            cost4.Leave           += textBox_Leave;
            cost5.Leave           += textBox_Leave;
            cost6.Leave           += textBox_Leave;
            cost7.Leave           += textBox_Leave;
            cost8.Leave           += textBox_Leave;
            cost9.Leave           += textBox_Leave;
            cost10.Leave          += textBox_Leave;
            title1.TextChanged    += TextBox_byte;
            title2.TextChanged    += TextBox_byte;
            title3.TextChanged    += TextBox_byte;
            title4.TextChanged    += TextBox_byte;
            TextBox[] numberTextBoxes = { f_cost1, cardnum1, tt_kcost2, exchange, tt_kcost1,cardnum2,cost10,
                                          cost9,cost6,cost8,cost5,cost7,cost4,cost3,cost2,cost1};
            foreach (TextBox tb in numberTextBoxes)
            {
                tb.KeyPress += textBox_KeyPress;
            }
            if (tt_kcost1 != null)
            {
                tt_kcost1.Text = "0";
            }

            if (tt_exchange != null)
            {
                tt_exchange.Text = "0";
            }
            if (pay != null)
            {
                pay.Text = "0";
            }

            if (tt_kcost4 != null)
            {
                tt_kcost4.Text = "0";
            }
            comboBox1.SelectedIndex = 0;
            comboBox2.SelectedIndex = 0;
            
            DateTime today = DateTime.Today;
            int currentYear = today.Year;
            int currentMonth = today.Month;
            DateTime previous15Days = today.AddDays(-15);
            DateTime next15Days = today.AddDays(15);


            dateEdit1.Text = previous15Days.ToString("yyyy-MM-dd");
            dateEdit2.Text = next15Days.ToString("yyyy-MM-dd");
            combo_year.Text = currentYear.ToString();
            search_cb.SelectedIndex = 0;
            CreateTable_GG();
            CreateTable_Rest();
            CreateTable_Post();
            CreateTable_Off();
            CreateTable_RP();
            CreateTable_Performance();
            CreateTable_NOMI();
            CreateTable_AIR();
            CreateTable_FREE();
            CreateTable_IB();
            CreateTable_Msg();
            grd_Off_Viewer.Columns["off_all" + currentMonth.ToString()].AppearanceCell.BackColor = Color.FromArgb(135, 206, 235, 128);
            grd_Off_Viewer.Columns["off_half" + currentMonth.ToString()].AppearanceCell.BackColor = Color.FromArgb(135, 206, 235, 128);

            if (!(Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "SMS"))
            {
                tab_Main.TabPages.Remove(tab_work); //  실적 전산팀 , sms 확인 가능 
            }


            if ((Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserID == "SMS"))
            {
                btn_add_notice.Visible = true;
                btn_off_save.Visible   = true;
                btn_user.Visible       = true;
                btn_nouser.Visible     = true;
                btn_del.Visible        = true;

            }
            else
            {
                grd_Off_Viewer.Columns["off_org"].OptionsColumn.ReadOnly = true;
                grd_Off_Viewer.Columns["off_orgadd"].OptionsColumn.ReadOnly = true;

                grd_Off_Viewer.Columns["off_start"].Visible = false;
                grd_Off_Viewer.Columns["off_day"].Visible = false;
            }

            if ((Common.comVarUserID == "SMS" || Common.comVarUserID == "DEV" || Common.comVarUserID == "LYS" || Common.comVarUserID == "PJK"))
            {
                grd_rest_Viewer.Columns["rest_sign"].OptionsColumn.AllowEdit = true;
                grd_rest_Viewer.Columns["rest_sign"].OptionsColumn.ReadOnly = false;
                btn_rest_sign.Visible = true;

            }

            if (Common.comVarUserDEPT != "전산팀")
            {
                tabReport.TabPages.Remove(tabServer);
                tab_Main.TabPages.Remove(tab_post); //  우편 추후에 사용
            }
            else
            {
                tab_Main.TabPages.Remove(tab_post); //  우편 추후에 사용
            }


            OffUnit("USER");
            PmUnit("USER");
            postcleanUnit();
            cleanpostDBUnit();
            btn_search_Click(null, null);
            lst_M_Date_click(null, null);
            NomiUnit();
            AIRUnit();
            FreeUnit();
            IBUnit();
           
        }

        public class ListBoxItem
        {
            public string Text { get; set; } // 표시될 텍스트
            public string Value { get; set; } // 숨겨진 값
            public string Value2 { get; set; }
            public override string ToString()
            {
                return Text; // ListBox에 표시될 텍스트
            }
        }

        private bool isInitialLoad = true;
        public void lst_M_Date_click(object sender, EventArgs e)
        {
            String userID = Common.comVarUserID.ToString();
            string sType  = tabReport.SelectedIndex.ToString();
            string tNameSTR = "";
            string tName = tabReport.TabPages[tabReport.SelectedIndex].Name.ToString().Trim().Replace("'", "");
            if (tName == "tabBefore")
            {
                tNameSTR = "0";
            }
            else if (tName == "tabAfter")
            {
                tNameSTR = "1";
            }
            else if (tName == "tabAdjust")
            {
                tNameSTR = "2";
            }
            else if (tName == "tabPay")
            {
                tNameSTR = "3";
            }
            else if (tName == "tabServer")
            {
                tNameSTR = "4";
            }
            else if (tName == "tabDraft")
            {
                tNameSTR = "5";
            }
            SqlDataReader dr_1;
            dr_1 = f_co_report.ReportSelect(userID, tNameSTR);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    // ListBox에 sDate를 표시하되, Tag 속성에 sReportCode를 저장
                    string sDate          = dr_1["sDate"].ToString();
                    string sReportCode    = dr_1["sReportCode"].ToString();
                    string sReportsubject = dr_1["sSubject"].ToString();
                    string sReportsort    = dr_1["sReportSort"].ToString();
                    ListBoxItem item = new ListBoxItem
                    {
                        Text = sDate  + " [ "+sReportsubject + " ]"  , // 표시될 텍스트
                        Value = sReportCode,
                        Value2 = sReportsort// 숨겨진 값
                    };

                    lst_M_Date.Items.Add(item);
                }
            }
            dr_1.Close();
            lst_M_Date.SelectedIndex = -1;
            isInitialLoad = false;
        }
        public void lst_M_Date_click_sub(object sender, EventArgs e)
        {
            lst_M_Date.Items.Clear();
            String userID = Common.comVarUserID.ToString();
            string sType = tabReport.SelectedIndex.ToString();
            string tNameSTR = "";
            string tName = tabReport.TabPages[tabReport.SelectedIndex].Name.ToString().Trim().Replace("'", "");
            string Search_Text = search_txt.Text.ToString();
            string Search_Item = search_cb.SelectedItem.ToString();
            if (tName == "tabBefore")
            {
                tNameSTR = "0";
            }
            else if (tName == "tabAfter")
            {
                tNameSTR = "1";
            }
            else if (tName == "tabAdjust")
            {
                tNameSTR = "2";
            }
            else if (tName == "tabPay")
            {
                tNameSTR = "3";
            }
            else if (tName == "tabServer")
            {
                tNameSTR = "4";
            }
            else if (tName == "tabDraft")
            {
                tNameSTR = "5";
            }
            SqlDataReader dr_1;
            if (Search_Item == "제목")
            {
                dr_1 = f_co_report.ReportSelect_Title(userID, tNameSTR, Search_Text);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        // ListBox에 sDate를 표시하되, Tag 속성에 sReportCode를 저장
                        string sDate = dr_1["sDate"].ToString();
                        string sReportCode = dr_1["sReportCode"].ToString();
                        string sReportsubject = dr_1["sSubject"].ToString();
                        string sReportsort = dr_1["sReportSort"].ToString();
                        ListBoxItem item = new ListBoxItem
                        {
                            Text = sDate + " [ " + sReportsubject + " ]", // 표시될 텍스트
                            Value = sReportCode,
                            Value2 = sReportsort// 숨겨진 값
                        };

                        lst_M_Date.Items.Add(item);
                    }
                }
                dr_1.Close();
            }
            else if (Search_Item == "내용")
            {
                dr_1 = f_co_report.ReportSelect_Text(userID, tNameSTR, Search_Text);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        // ListBox에 sDate를 표시하되, Tag 속성에 sReportCode를 저장
                        string sDate = dr_1["sDate"].ToString();
                        string sReportCode = dr_1["sReportCode"].ToString();
                        string sReportsubject = dr_1["sSubject"].ToString();
                        string sReportsort = dr_1["sReportSort"].ToString();
                        ListBoxItem item = new ListBoxItem
                        {
                            Text = sDate + " [ " + sReportsubject + " ]", // 표시될 텍스트
                            Value = sReportCode,
                            Value2 = sReportsort// 숨겨진 값
                        };

                        lst_M_Date.Items.Add(item);
                    }
                }
                dr_1.Close();
                
            }

            
            lst_M_Date.SelectedIndex = -1;
            isInitialLoad = false;
        }
        private void reset_bt_Click(object sender, EventArgs e)
        {
            lst_M_Date.Items.Clear();
            lst_M_Date_click(null, null);
            search_txt.Text = "";
        }
        private void lst_M_Date_SelectedIndexChanged(object sender, EventArgs e)
        {
            // 선택된 항목이 있는지 확인
            if (isInitialLoad)
                return;

            if (lst_M_Date.SelectedIndex != -1)
            {
                Report_new_button_Click(null, null);
                ListBoxItem selectedItem = (ListBoxItem)lst_M_Date.SelectedItem;
                string sReportCode       = selectedItem.Value;
                string userID            = Common.comVarUserID.ToString();
                SqlDataReader dr_1       = f_co_report.ReportSelect(sReportCode);

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        if (dr_1["sType"].ToString() =="0")
                        {
                            name_1.Text        = dr_1["sName"].ToString();
                            dept_1.Text        = dr_1["sDept"].ToString();
                            position_1.Text    = dr_1["sPosition"].ToString();
                            dateEdit3.DateTime = Convert.ToDateTime(dr_1["sStartDate"]);
                            dateEdit4.DateTime = Convert.ToDateTime(dr_1["sEndDate"]);
                            text_2.Text        = dr_1["sNote"].ToString();                          
                            member_1.Text      = dr_1["sCompanion"].ToString();
                            location_1.Text    = dr_1["sLocation"].ToString();
                            company_1.Text     = dr_1["sCustname"].ToString();
                            cost_1.Text        = dr_1["sCost"].ToString();
                            title1.Text        = dr_1["sSubject"].ToString();
                            code1.Text         = dr_1["sReportCode"].ToString();
                        }
                        if (dr_1["sType"].ToString() == "1")
                        {                       
                            name_6.Text         = dr_1["sName"].ToString();
                            dept_6.Text         = dr_1["sDept"].ToString();
                            position_6.Text     = dr_1["sPosition"].ToString();
                            dateEdit9.DateTime  = Convert.ToDateTime(dr_1["sStartDate"]);
                            dateEdit10.DateTime = Convert.ToDateTime(dr_1["sEndDate"]);
                            text_3.Text         = dr_1["sNote"].ToString();
                            member_3.Text       = dr_1["sCompanion"].ToString();
                            location_3.Text     = dr_1["sLocation"].ToString();
                            company_3.Text      = dr_1["sCustname"].ToString();
                            title6.Text         = dr_1["sSubject"].ToString();
                            code6.Text          = dr_1["sReportCode"].ToString();
                        }

                        if (dr_1["sType"].ToString() == "2")
                        {
                            string[] values1 = dr_1["sBankSTR"].ToString().Split(new string[] { "&#" }, StringSplitOptions.None);
                            if (values1.Length > 0) cardnum1.Text = values1[0].Trim();
                            if (values1.Length > 1) comboBox3.Text = values1[1].Trim();

                            //  DataTable 초기화 후 생성
                            _tbl_Report = new DataTable();
                            _tbl_Report.Columns.Clear();
                            if (!_tbl_Report.Columns.Contains("g_date1")) _tbl_Report.Columns.Add("g_date1", typeof(string));
                            if (!_tbl_Report.Columns.Contains("g_use1")) _tbl_Report.Columns.Add("g_use1", typeof(string));
                            if (!_tbl_Report.Columns.Contains("g_cost1")) _tbl_Report.Columns.Add("g_cost1", typeof(string));
                            if (!_tbl_Report.Columns.Contains("g_bill1")) _tbl_Report.Columns.Add("g_bill1", typeof(string));

                            string[] values = dr_1["sNote"].ToString().Split(new string[] { "&#", "&%$#" }, StringSplitOptions.None);

                            for (int i = 0; i < values.Length; i += 4)
                            {
                                if (i + 3 < values.Length)
                                {
                                    DataRow row = _tbl_Report.NewRow();
                                    row["g_date1"] = values[i].Trim();
                                    row["g_use1"]  = values[i + 1].Trim();
                                    row["g_cost1"] = values[i + 2].Trim();
                                    row["g_bill1"] = values[i + 3].Trim();
                                    _tbl_Report.Rows.Add(row);
                                }
                            }

                            // GridControl에 DataTable 바인딩
                            gridControl1.DataSource = _tbl_Report;

                            // GridControl 갱신


                            name_2.Text             = dr_1["sName"].ToString();
                            dept_2.Text             = dr_1["sDept"].ToString();
                            position_2.Text         = dr_1["sPosition"].ToString();
                            dateEdit8.DateTime      = Convert.ToDateTime(dr_1["sStartDate"]);
                            dateEdit7.DateTime      = Convert.ToDateTime(dr_1["sEndDate"]);
                            comboBox1.SelectedIndex = Convert.ToInt32(dr_1["sTrip"]);
                            member_2.Text           = dr_1["sCompanion"].ToString();
                            location_2.Text         = dr_1["sLocation"].ToString();
                            company_2.Text          = dr_1["sCustname"].ToString();
                            cardnum1.Text           = dr_1["sBankSTR"].ToString();
                            title2.Text             = dr_1["sSubject"].ToString();
                            code2.Text              = dr_1["sReportCode"].ToString();
                            if (comboBox1.SelectedIndex == 0)
                            {
                              
                                tt_kcost1.Enabled = false;
                                CalculateTotalCost();
                            }
                            else if (comboBox1.SelectedIndex == 1)
                            {
                                string[] values2 = dr_1["sLocation"].ToString().Split(new string[] { "&#" }, StringSplitOptions.None);
                                if (values2.Length > 0) location_2.Text = values2[0].Trim();
                                if (values2.Length > 1) comboBox2.Text  = values2[1].Trim();
                                tt_kcost2.Text                          = dr_1["sTotal"].ToString();
                                exchange.Text                           = dr_1["sExchange"].ToString();
                                CalculateTotalCost();
                                tt_kcost1.Enabled = true;
                            }
                            else if (comboBox1.SelectedIndex == 2)
                            {
                                string[] values2 = dr_1["sLocation"].ToString().Split(new string[] { "&#" }, StringSplitOptions.None);
                                if (values2.Length > 0) location_2.Text = values2[0].Trim();
                                if (values2.Length > 1) comboBox2.Text  = values2[1].Trim();
                                
                                CalculateTotalCost();
                                tt_kcost1.Text    = dr_1["sTotal"].ToString();
                                tt_kcost1.Enabled = true;
                            }
                            gridControl1.RefreshDataSource();
                            gridView5.RefreshData();

                            // UI 갱신
                            this.Refresh();
                        }

                        if (dr_1["sType"].ToString() == "3")
                        {
                            string[] values1 = dr_1["sBankSTR"].ToString().Split(new string[] { "&#" }, StringSplitOptions.None);
                            if (values1.Length > 0) cardnum2.Text  = values1[0].Trim();
                            if (values1.Length > 1) comboBox4.Text = values1[1].Trim();
                            text_1.Text                            = dr_1["sNote"].ToString();
                            name_3.Text                            = dr_1["sName"].ToString();
                            dept_3.Text                            = dr_1["sDept"].ToString();
                            position_3.Text                        = dr_1["sPosition"].ToString();
                            cardnum2.Text                          = dr_1["sBankSTR"].ToString();
                            title3.Text                            = dr_1["sSubject"].ToString();
                            code3.Text                             = dr_1["sReportCode"].ToString();
                            tt_kcost3.Text                         = dr_1["sTotal"].ToString();

                            string[] textBoxNames = { "s_date1", "s_use1", "s_cost1", "s_date2", "s_use2", "s_cost2",
                                      "s_date3", "s_use3", "s_cost3", "s_date4", "s_use4", "s_cost4",
                                      "s_date5", "s_use5", "s_cost5", "s_date6", "s_use6", "s_cost6",
                                      "s_date7", "s_use7", "s_cost7", "s_date8", "s_use8", "s_cost8",
                                      "s_date9", "s_use9", "s_cost9", "s_date10", "s_use10", "s_cost10" };

                            string[] values = dr_1["sNote"].ToString().Split(new string[] { "&#", "&%$#" }, StringSplitOptions.None);
                            for (int i = 0; i < textBoxNames.Length && i < values.Length; i++)
                            {
                                Control[] controls = this.Controls.Find(textBoxNames[i], true);
                                if (controls.Length > 0 && controls[0] is TextBox)
                                {
                                    ((TextBox)controls[0]).Text = values[i].Trim();
                                }
                            }
                        }

                        if (dr_1["sType"].ToString() == "4")
                        {
                            string[] values1 = dr_1["sBankSTR"].ToString().Split(new string[] { "&#" }, StringSplitOptions.None);
                            if (values1.Length > 0) cardnum3.Text = values1[0].Trim();
                            if (values1.Length > 1) name.Text = values1[1].Trim();
                            if (values1.Length > 2) comboBox5.Text = values1[2].Trim();

                            string[] textBoxNames = { "use1", "date1", "cost1", "text1", "use2", "date2", "cost2", "text2",
                                      "use3", "date3", "cost3", "text3", "use4", "date4", "cost4", "text4",
                                      "use5", "date5", "cost5", "text5", "use6", "date6", "cost6", "text6",
                                      "use7", "date7", "cost7", "text7", "use8", "date8", "cost8", "text8",
                                      "use9", "date9", "cost9", "text9", "use10", "date10", "cost10", "text10" };

                            string[] values = dr_1["sNote"].ToString().Split(new string[] { "&#", "&%$#" }, StringSplitOptions.None);
                            for (int i = 0; i < textBoxNames.Length && i < values.Length; i++)
                            {
                                Control[] controls = this.Controls.Find(textBoxNames[i], true);
                                if (controls.Length > 0 && controls[0] is TextBox)
                                {
                                    ((TextBox)controls[0]).Text = values[i].Trim();
                                }
                            }

                            name_4.Text     = dr_1["sName"].ToString();
                            dept_4.Text     = dr_1["sDept"].ToString();
                            position_4.Text = dr_1["sPosition"].ToString();
                            title4.Text     = dr_1["sSubject"].ToString();
                            code4.Text      = dr_1["sReportCode"].ToString();
                        }
                        if (dr_1["sType"].ToString() == "5")
                        {
                            name_5.Text      = dr_1["sName"].ToString();
                            dept_5.Text      = dr_1["sDept"].ToString();
                            position_5.Text  = dr_1["sPosition"].ToString();
                            text_5.Text      = dr_1["sNote"].ToString();
                            Draft_pay.Text   = dr_1["sTotal"].ToString();
                            buy_Place.Text   = dr_1["sLocation"].ToString();
                            Draft_Title.Text = dr_1["sCustname"].ToString();
                            title5.Text      = dr_1["sSubject"].ToString();
                            code5.Text       = dr_1["sReportCode"].ToString();
                        }
                    }
                }

                dr_1.Close();
            }
        }
        private void CalculateTotalCost()
        {
            double totalCost = 0.0;

            // DataTable의 모든 행을 순회하며 g_cost1 값 합산
            foreach (DataRow row in _tbl_Report.Rows)
            {
                if (row["g_cost1"] != null && !string.IsNullOrWhiteSpace(row["g_cost1"].ToString()))
                {
                    double value;
                    if (double.TryParse(row["g_cost1"].ToString().Replace(",", ""), out value))
                    {
                        totalCost += value;
                    }
                }
            }

            // 합산 결과를 tt_kcost1에 표시
            if (tt_kcost1 != null && comboBox1.SelectedIndex == 0)
            {
                tt_kcost1.Text = totalCost.ToString("N0");
                
            }
            else if (tt_exchange != null && comboBox1.SelectedIndex == 2){
                tt_exchange.Text = totalCost.ToString("N0");
                tt_kcost1.Text   = "";
            }

            else if (pay != null && comboBox1.SelectedIndex == 1)
            {
                pay.Text       = totalCost.ToString("N0");
                tt_kcost1.Text = "";
            }
        }
        private bool isAscending = false; // 정렬 상태를 저장하는 변수

        private void btn_Sort_Click(object sender, EventArgs e)
        {
            List<ListBoxItem> items = new List<ListBoxItem>();

            // 기존 ListBox 아이템을 리스트로 저장
            foreach (ListBoxItem item in lst_M_Date.Items)
            {
                items.Add(item);
            }

            // 정렬 변경
            if (isAscending)
            {
                items = items.OrderByDescending(i => i.Value2).ToList(); // 내림차순
            }
            else
            {
                items = items.OrderBy(i => i.Value2).ToList(); // 오름차순
            }

            // 리스트 박스 갱신
            lst_M_Date.Items.Clear();
            foreach (var item in items)
            {
                lst_M_Date.Items.Add(item);
            }

            // 정렬 상태 토글
            isAscending = !isAscending;
        }
        private DataTable CreateTable_RP()
        {
            DataTable dt = new DataTable();
            if (!dt.Columns.Contains("g_date1"))
                dt.Columns.Add("g_date1", typeof(string));
            if (!dt.Columns.Contains("g_use1"))
                dt.Columns.Add("g_use1", typeof(string));
            if (!dt.Columns.Contains("g_cost1"))
                dt.Columns.Add("g_cost1", typeof(string));
            if (!dt.Columns.Contains("g_bill1"))
                dt.Columns.Add("g_bill1", typeof(string));



            return _tbl_Report;
        }
        private DataTable CreateTable_GG()
        {
            _tbl_GongGI.Columns.Add("gg_code", typeof(string));
            _tbl_GongGI.Columns.Add("gg_import", typeof(string));
            _tbl_GongGI.Columns.Add("gg_date", typeof(string));
            _tbl_GongGI.Columns.Add("gg_subject", typeof(string));
            _tbl_GongGI.Columns.Add("gg_note", typeof(string));
            _tbl_GongGI.Columns.Add("gg_write", typeof(string));

            return _tbl_GongGI;
        }
        private DataTable CreateTable_Msg()
        {
            _tbl_Msg.Columns.Add("msg_code", typeof(string));

            _tbl_Msg.Columns.Add("msg_date", typeof(string));

            _tbl_Msg.Columns.Add("msg_note", typeof(string));
            _tbl_Msg.Columns.Add("msg_write", typeof(string));

            return _tbl_Msg;
        }

        private DataTable CreateTable_Rest()
        {
            _tbl_Rest.Columns.Add("rest_code", typeof(string));
            _tbl_Rest.Columns.Add("rest_sign", typeof(string));
            _tbl_Rest.Columns.Add("rest_type", typeof(string));
            _tbl_Rest.Columns.Add("rest_sdate", typeof(string));
            _tbl_Rest.Columns.Add("rest_edate", typeof(string));
            _tbl_Rest.Columns.Add("rest_cnt", typeof(string));
            _tbl_Rest.Columns.Add("rest_time", typeof(string));
            _tbl_Rest.Columns.Add("rest_write", typeof(string));

            return _tbl_Rest;
        }

        private DataTable CreateTable_Post()
        {
            _tbl_Post.Columns.Add("post_code", typeof(string));
            _tbl_Post.Columns.Add("post_date", typeof(string));
            _tbl_Post.Columns.Add("post_type", typeof(string));
            _tbl_Post.Columns.Add("post_note", typeof(string));
            _tbl_Post.Columns.Add("post_write", typeof(string));

            return _tbl_Post;
        }

        private DataTable CreateTable_Off()
        {
            _tbl_OFF.Columns.Add("off_code", typeof(string));
            _tbl_OFF.Columns.Add("off_name", typeof(string));
            _tbl_OFF.Columns.Add("off_start", typeof(string));
            _tbl_OFF.Columns.Add("off_day", typeof(string));
            _tbl_OFF.Columns.Add("off_org", typeof(string));
            _tbl_OFF.Columns.Add("off_orgadd", typeof(string));
            _tbl_OFF.Columns.Add("off_cnt", typeof(string));
            _tbl_OFF.Columns.Add("off_unuse", typeof(string));

            _tbl_OFF.Columns.Add("off_all1", typeof(string));
            _tbl_OFF.Columns.Add("off_all2", typeof(string));
            _tbl_OFF.Columns.Add("off_all3", typeof(string));
            _tbl_OFF.Columns.Add("off_all4", typeof(string));
            _tbl_OFF.Columns.Add("off_all5", typeof(string));
            _tbl_OFF.Columns.Add("off_all6", typeof(string));
            _tbl_OFF.Columns.Add("off_all7", typeof(string));
            _tbl_OFF.Columns.Add("off_all8", typeof(string));
            _tbl_OFF.Columns.Add("off_all9", typeof(string));
            _tbl_OFF.Columns.Add("off_all10", typeof(string));
            _tbl_OFF.Columns.Add("off_all11", typeof(string));
            _tbl_OFF.Columns.Add("off_all12", typeof(string));

            _tbl_OFF.Columns.Add("off_half1", typeof(string));
            _tbl_OFF.Columns.Add("off_half2", typeof(string));
            _tbl_OFF.Columns.Add("off_half3", typeof(string));
            _tbl_OFF.Columns.Add("off_half4", typeof(string));
            _tbl_OFF.Columns.Add("off_half5", typeof(string));
            _tbl_OFF.Columns.Add("off_half6", typeof(string));
            _tbl_OFF.Columns.Add("off_half7", typeof(string));
            _tbl_OFF.Columns.Add("off_half8", typeof(string));
            _tbl_OFF.Columns.Add("off_half9", typeof(string));
            _tbl_OFF.Columns.Add("off_half10", typeof(string));
            _tbl_OFF.Columns.Add("off_half11", typeof(string));
            _tbl_OFF.Columns.Add("off_half12", typeof(string));

            return _tbl_OFF;
        }
        private DataTable CreateTable_Performance()
        {                                 
            _tbl_Performance.Columns.Add("pm_code", typeof(string));
            _tbl_Performance.Columns.Add("pm_name", typeof(string));
            _tbl_Performance.Columns.Add("pm_team", typeof(string));                                         
            _tbl_Performance.Columns.Add("month_1", typeof(decimal));
            _tbl_Performance.Columns.Add("month_2", typeof(decimal));
            _tbl_Performance.Columns.Add("month_3", typeof(decimal));
            _tbl_Performance.Columns.Add("month_4", typeof(decimal));
            _tbl_Performance.Columns.Add("month_5", typeof(decimal));
            _tbl_Performance.Columns.Add("month_6", typeof(decimal));
            _tbl_Performance.Columns.Add("month_7", typeof(decimal));
            _tbl_Performance.Columns.Add("month_8", typeof(decimal));
            _tbl_Performance.Columns.Add("month_9", typeof(decimal));
            _tbl_Performance.Columns.Add("month_10", typeof(decimal));
            _tbl_Performance.Columns.Add("month_11", typeof(decimal));
            _tbl_Performance.Columns.Add("month_12", typeof(decimal));
            _tbl_Performance.Columns.Add("pm_tt", typeof(decimal));
 


            return _tbl_Performance;
        }
        private DataTable CreateTable_NOMI()
        {
            _tbl_NOMI.Columns.Add("r_NOMIPS", typeof(string));
            _tbl_NOMI.Columns.Add("r_NOMIName", typeof(string));
            _tbl_NOMI.Columns.Add("r_NOMITotal", typeof(decimal));



            return _tbl_NOMI;
        }
        private DataTable CreateTable_AIR()
        {
            _tbl_AIR.Columns.Add("r_AIRPS", typeof(string));
            _tbl_AIR.Columns.Add("r_AIRName", typeof(string));
            _tbl_AIR.Columns.Add("r_AIRTotal", typeof(decimal));



            return _tbl_AIR;
        }
        private DataTable CreateTable_FREE()
        {
            _tbl_FREE.Columns.Add("r_FREEPS", typeof(string));
            _tbl_FREE.Columns.Add("r_FREEName", typeof(string));
            _tbl_FREE.Columns.Add("r_FREETotal", typeof(decimal));



            return _tbl_FREE;
        }
        private DataTable CreateTable_IB()
        {
            _tbl_IB.Columns.Add("r_IBPS", typeof(string));
            _tbl_IB.Columns.Add("r_IBName", typeof(string));
            _tbl_IB.Columns.Add("r_IBTotal", typeof(decimal));



            return _tbl_IB;
        }
        private void cleanpostDBUnit()
        {
            string myName = Common.comVarUser_K_Name;
            string sToday = "1";
            int today = DateTime.Now.Day;
            sToday = today.ToString().Trim();

            SqlDataReader dt_CleanPost = f_om_notics.get_CleanPost();
            if (dt_CleanPost.HasRows)
            {
                while (dt_CleanPost.Read())
                {
                    txt_month.Text   = dt_CleanPost["sMonth"].ToString().Trim();
                    txt_day1.Text    = dt_CleanPost["sDay1"].ToString().Trim();
                    txt_day2.Text    = dt_CleanPost["sDay2"].ToString().Trim();
                    txt_day3.Text    = dt_CleanPost["sDay3"].ToString().Trim();
                    txt_day4.Text    = dt_CleanPost["sDay4"].ToString().Trim();
                    txt_day5.Text    = dt_CleanPost["sDay5"].ToString().Trim();
                    txt_day6.Text    = dt_CleanPost["sDay6"].ToString().Trim();
                    txt_day7.Text    = dt_CleanPost["sDay7"].ToString().Trim();
                    txt_day8.Text    = dt_CleanPost["sDay8"].ToString().Trim();
                    txt_day9.Text    = dt_CleanPost["sDay9"].ToString().Trim();
                    txt_day10.Text   = dt_CleanPost["sDay10"].ToString().Trim();
                    txt_day11.Text   = dt_CleanPost["sDay11"].ToString().Trim();
                    txt_day12.Text   = dt_CleanPost["sDay12"].ToString().Trim();
                    txt_day13.Text   = dt_CleanPost["sDay13"].ToString().Trim();
                    txt_day14.Text   = dt_CleanPost["sDay14"].ToString().Trim();
                    txt_day15.Text   = dt_CleanPost["sDay15"].ToString().Trim();
                    txt_day16.Text   = dt_CleanPost["sDay16"].ToString().Trim();
                    txt_day17.Text   = dt_CleanPost["sDay17"].ToString().Trim();
                    txt_day18.Text   = dt_CleanPost["sDay18"].ToString().Trim();
                    txt_day19.Text   = dt_CleanPost["sDay19"].ToString().Trim();
                    txt_day20.Text   = dt_CleanPost["sDay20"].ToString().Trim();
                    txt_day21.Text   = dt_CleanPost["sDay21"].ToString().Trim();
                    txt_day22.Text   = dt_CleanPost["sDay22"].ToString().Trim();
                    txt_day23.Text   = dt_CleanPost["sDay23"].ToString().Trim();
                    txt_day24.Text   = dt_CleanPost["sDay24"].ToString().Trim();
                    txt_day25.Text   = dt_CleanPost["sDay25"].ToString().Trim();
                    txt_clean1.Text  = dt_CleanPost["sClean1"].ToString().Trim();
                    txt_clean2.Text  = dt_CleanPost["sClean2"].ToString().Trim();
                    txt_clean3.Text  = dt_CleanPost["sClean3"].ToString().Trim();
                    txt_clean4.Text  = dt_CleanPost["sClean4"].ToString().Trim();
                    txt_clean5.Text  = dt_CleanPost["sClean5"].ToString().Trim();
                    txt_clean6.Text  = dt_CleanPost["sClean6"].ToString().Trim();
                    txt_clean7.Text  = dt_CleanPost["sClean7"].ToString().Trim();
                    txt_clean8.Text  = dt_CleanPost["sClean8"].ToString().Trim();
                    txt_clean9.Text  = dt_CleanPost["sClean9"].ToString().Trim();
                    txt_clean10.Text = dt_CleanPost["sClean10"].ToString().Trim();
                    txt_clean11.Text = dt_CleanPost["sClean11"].ToString().Trim();
                    txt_clean12.Text = dt_CleanPost["sClean12"].ToString().Trim();
                    txt_clean13.Text = dt_CleanPost["sClean13"].ToString().Trim();
                    txt_clean14.Text = dt_CleanPost["sClean14"].ToString().Trim();
                    txt_clean15.Text = dt_CleanPost["sClean15"].ToString().Trim();
                    txt_clean16.Text = dt_CleanPost["sClean16"].ToString().Trim();
                    txt_clean17.Text = dt_CleanPost["sClean17"].ToString().Trim();
                    txt_clean18.Text = dt_CleanPost["sClean18"].ToString().Trim();
                    txt_clean19.Text = dt_CleanPost["sClean19"].ToString().Trim();
                    txt_clean20.Text = dt_CleanPost["sClean20"].ToString().Trim();
                    txt_clean21.Text = dt_CleanPost["sClean21"].ToString().Trim();
                    txt_clean22.Text = dt_CleanPost["sClean22"].ToString().Trim();
                    txt_clean23.Text = dt_CleanPost["sClean23"].ToString().Trim();
                    txt_clean24.Text = dt_CleanPost["sClean24"].ToString().Trim();
                    txt_clean25.Text = dt_CleanPost["sClean25"].ToString().Trim();
                    txt_post1.Text   = dt_CleanPost["sPost1"].ToString().Trim();
                    txt_post2.Text   = dt_CleanPost["sPost2"].ToString().Trim();
                    txt_post3.Text   = dt_CleanPost["sPost3"].ToString().Trim();
                    txt_post4.Text   = dt_CleanPost["sPost4"].ToString().Trim();
                    txt_post5.Text   = dt_CleanPost["sPost5"].ToString().Trim();
                    txt_post6.Text   = dt_CleanPost["sPost6"].ToString().Trim();
                    txt_post7.Text   = dt_CleanPost["sPost7"].ToString().Trim();
                    txt_post8.Text   = dt_CleanPost["sPost8"].ToString().Trim();
                    txt_post9.Text   = dt_CleanPost["sPost9"].ToString().Trim();
                    txt_post10.Text  = dt_CleanPost["sPost10"].ToString().Trim();
                    txt_post11.Text  = dt_CleanPost["sPost11"].ToString().Trim();
                    txt_post12.Text  = dt_CleanPost["sPost12"].ToString().Trim();
                    txt_post13.Text  = dt_CleanPost["sPost13"].ToString().Trim();
                    txt_post14.Text  = dt_CleanPost["sPost14"].ToString().Trim();
                    txt_post15.Text  = dt_CleanPost["sPost15"].ToString().Trim();
                    txt_post16.Text  = dt_CleanPost["sPost16"].ToString().Trim();
                    txt_post17.Text  = dt_CleanPost["sPost17"].ToString().Trim();
                    txt_post18.Text  = dt_CleanPost["sPost18"].ToString().Trim();
                    txt_post19.Text  = dt_CleanPost["sPost19"].ToString().Trim();
                    txt_post20.Text  = dt_CleanPost["sPost20"].ToString().Trim();
                    txt_post21.Text  = dt_CleanPost["sPost21"].ToString().Trim();
                    txt_post22.Text  = dt_CleanPost["sPost22"].ToString().Trim();
                    txt_post23.Text  = dt_CleanPost["sPost23"].ToString().Trim();
                    txt_post24.Text  = dt_CleanPost["sPost24"].ToString().Trim();
                    txt_post25.Text  = dt_CleanPost["sPost25"].ToString().Trim();


                    RichTextBox[] textBoxes0 = new RichTextBox[] {
                                                            txt_day1,  txt_day2, txt_day3,  txt_day4,  txt_day5,
                                                            txt_day6,  txt_day7, txt_day8,  txt_day9,  txt_day10,
                                                            txt_day11, txt_day12,txt_day13, txt_day14, txt_day15,
                                                            txt_day16, txt_day17,txt_day18, txt_day19, txt_day20,
                                                            txt_day21, txt_day22,txt_day23, txt_day24, txt_day25
                                                        };


                    for (int i = 0; i < textBoxes0.Length; i++)
                    {
                        if (sToday == textBoxes0[i].Text.ToString().Trim())
                        {
                            textBoxes0[i].ForeColor = Color.Maroon;
                        }
                    }


                    RichTextBox[] textBoxes = new RichTextBox[] {
                                                            txt_clean1, txt_clean2, txt_clean3, txt_clean4, txt_clean5,
                                                            txt_clean6, txt_clean7, txt_clean8, txt_clean9, txt_clean10,
                                                            txt_clean11, txt_clean12, txt_clean13, txt_clean14, txt_clean15,
                                                            txt_clean16, txt_clean17, txt_clean18, txt_clean19, txt_clean20,
                                                            txt_clean21, txt_clean22, txt_clean23, txt_clean24, txt_clean25
                                                        };


                    for (int i = 0; i < textBoxes.Length; i++)
                    {
                        if (myName == textBoxes[i].Text.ToString().Trim())
                        {
                            textBoxes[i].ForeColor = Color.Maroon;
                        }
                    }

                    RichTextBox[] textBoxes2 = new RichTextBox[] {
                                                            txt_post1,  txt_post2,  txt_post3,  txt_post4,  txt_post5,
                                                            txt_post6,  txt_post7,  txt_post8,  txt_post9,  txt_post10,
                                                            txt_post11, txt_post12, txt_post13, txt_post14, txt_post15,
                                                            txt_post16, txt_post17, txt_post18, txt_post19, txt_post20,
                                                            txt_post21, txt_post22, txt_post23, txt_post24, txt_post25
                                                        };


                    for (int i = 0; i < textBoxes2.Length; i++)
                    {
                        if (myName == textBoxes2[i].Text.ToString().Trim())
                        {
                            textBoxes2[i].ForeColor = Color.Maroon;
                        }
                    }


                }
            }
            dt_CleanPost.Close();


        }

        private void postcleanUnit()
        {

            txt_user.Text     = Common.comVarUserID.ToString().Trim();
            txt_name.Text     = Common.comVarUser_K_Name.ToString().Trim();
            txt_team.Text     = Common.comVarUserDEPT.ToString().Trim();
            txt_position.Text = Common.comVarUserPosition.ToString().Trim();
            txt_offcnt.Text   = f_co_user.Get_USER_OFF_CNT(Common.comVarUserID.ToString().Trim(), DateTime.Now.Year.ToString());
            name_1.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_1.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_1.Text   = Common.comVarUserPosition.ToString().Trim();
            name_6.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_6.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_6.Text   = Common.comVarUserPosition.ToString().Trim();
            name_2.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_2.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_2.Text   = Common.comVarUserPosition.ToString().Trim();
            name_3.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_3.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_3.Text   = Common.comVarUserPosition.ToString().Trim();
            name_4.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_4.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_4.Text   = Common.comVarUserPosition.ToString().Trim();
            name_5.Text       = Common.comVarUser_K_Name.ToString().Trim();
            dept_5.Text       = Common.comVarUserDEPT.ToString().Trim();
            position_5.Text   = Common.comVarUserPosition.ToString().Trim();

            RichTextBox[] textDay = new RichTextBox[]
            {
                txt_day1,  txt_day2,  txt_day3,  txt_day4,  txt_day5,
                txt_day6,  txt_day7,  txt_day8,  txt_day9,  txt_day10,
                txt_day11, txt_day12, txt_day13, txt_day14, txt_day15,
                txt_day16, txt_day17, txt_day18, txt_day19, txt_day20,
                txt_day21, txt_day22, txt_day23, txt_day24, txt_day25
            };

            RichTextBox[] textClean = new RichTextBox[]
            {
                txt_clean1,  txt_clean2,  txt_clean3,  txt_clean4,  txt_clean5,
                txt_clean6,  txt_clean7,  txt_clean8,  txt_clean9,  txt_clean10,
                txt_clean11, txt_clean12, txt_clean13, txt_clean14, txt_clean15,
                txt_clean16, txt_clean17, txt_clean18, txt_clean19, txt_clean20,
                txt_clean21, txt_clean22, txt_clean23, txt_clean24, txt_clean25
            };

            RichTextBox[] textPost = new RichTextBox[]
            {
                txt_post1,  txt_post2,  txt_post3,  txt_post4,  txt_post5,
                txt_post6,  txt_post7,  txt_post8,  txt_post9,  txt_post10,
                txt_post11, txt_post12, txt_post13, txt_post14, txt_post15,
                txt_post16, txt_post17, txt_post18, txt_post19, txt_post20,
                txt_post21, txt_post22, txt_post23, txt_post24, txt_post25
            };


            txt_month.SelectionAlignment = System.Windows.Forms.HorizontalAlignment.Center;
            foreach (var textBox in textDay)
            {
                textBox.SelectAll();
                textBox.SelectionAlignment = System.Windows.Forms.HorizontalAlignment.Center;
                if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀")
                {
                    textBox.ReadOnly    = false;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
                    cmd_Save.Visible    = true;

                }
                else
                {
                    textBox.ReadOnly    = true;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.None;
                    cmd_Save.Visible    = false;

                }
                textBox.DeselectAll();
            }

            foreach (var textBox in textClean)
            {
                textBox.SelectAll();
                textBox.SelectionAlignment = System.Windows.Forms.HorizontalAlignment.Center;
                if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀")
                {
                    textBox.ReadOnly    = false;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
                    cmd_Save.Visible    = true;

                }
                else
                {
                    textBox.ReadOnly    = true;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.None;
                    cmd_Save.Visible    = false;

                }
                textBox.DeselectAll();
            }

            foreach (var textBox in textPost)
            {
                textBox.SelectAll();
                textBox.SelectionAlignment = System.Windows.Forms.HorizontalAlignment.Center;
                if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀")
                {
                    textBox.ReadOnly    = false;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
                    cmd_Save.Visible    = true;
                    cmd_reflesh.Visible = true;

                }
                else
                {
                    textBox.ReadOnly    = true;
                    textBox.BorderStyle = System.Windows.Forms.BorderStyle.None;
                    cmd_Save.Visible    = false;
                    cmd_reflesh.Visible = false;

                }
                textBox.DeselectAll();
            }

        }



        private void btn_add_notice_Click(object sender, EventArgs e)
        {
            frmForman_pop_gonggi pop_gg = new frmForman_pop_gonggi();

            pop_gg.StartPosition   = FormStartPosition.CenterScreen;
            pop_gg.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result    = pop_gg.ShowDialog(this);


            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }

        }


        private void btn_add_rest_Click(object sender, EventArgs e)
        {
            frmForman_pop_rest pop_rest = new frmForman_pop_rest();

            pop_rest.StartPosition   = FormStartPosition.CenterParent;
            pop_rest.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result      = pop_rest.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                // btn_search_Click(null, null);
            }
        }

        private void btn_add_post_Click(object sender, EventArgs e)
        {
            frmForman_pop_post pop_post = new frmForman_pop_post();

            pop_post.StartPosition   = FormStartPosition.CenterParent;
            pop_post.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result      = pop_post.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }
        private void btn_add_msg_Click(object sender, EventArgs e)
        {
            frmForman_pop_msg pop_msg = new frmForman_pop_msg();

            pop_msg.StartPosition = FormStartPosition.CenterParent;
            pop_msg.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result = pop_msg.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            string sResult = "";

            DialogResult sYesNo = XtraMessageBox.Show("수정하시겠습니까...?   ", "[ Up-date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel") return;
            else
            {
                sResult = f_om_notics.update_CleanPost(txt_month.Text.Trim(),
                                                       txt_day1.Text.Trim(), txt_day2.Text.Trim(), txt_day3.Text.Trim(), txt_day4.Text.Trim(), txt_day5.Text.Trim(), txt_day6.Text.Trim(),
                                                       txt_day7.Text.Trim(), txt_day8.Text.Trim(), txt_day9.Text.Trim(), txt_day10.Text.Trim(), txt_day11.Text.Trim(), txt_day12.Text.Trim(),
                                                       txt_day13.Text.Trim(), txt_day14.Text.Trim(), txt_day15.Text.Trim(), txt_day16.Text.Trim(), txt_day17.Text.Trim(), txt_day18.Text.Trim(),
                                                       txt_day19.Text.Trim(), txt_day20.Text.Trim(), txt_day21.Text.Trim(), txt_day22.Text.Trim(), txt_day23.Text.Trim(), txt_day24.Text.Trim(), txt_day25.Text.Trim(),
                                                       txt_clean1.Text.Trim(), txt_clean2.Text.Trim(), txt_clean3.Text.Trim(), txt_clean4.Text.Trim(), txt_clean5.Text.Trim(), txt_clean6.Text.Trim(),
                                                       txt_clean7.Text.Trim(), txt_clean8.Text.Trim(), txt_clean9.Text.Trim(), txt_clean10.Text.Trim(), txt_clean11.Text.Trim(), txt_clean12.Text.Trim(),
                                                       txt_clean13.Text.Trim(), txt_clean14.Text.Trim(), txt_clean15.Text.Trim(), txt_clean16.Text.Trim(), txt_clean17.Text.Trim(), txt_clean18.Text.Trim(),
                                                       txt_clean19.Text.Trim(), txt_clean20.Text.Trim(), txt_clean21.Text.Trim(), txt_clean22.Text.Trim(), txt_clean23.Text.Trim(), txt_clean24.Text.Trim(), txt_clean25.Text.Trim(),
                                                       txt_post1.Text.Trim(), txt_post2.Text.Trim(), txt_post3.Text.Trim(), txt_post4.Text.Trim(), txt_post5.Text.Trim(), txt_post6.Text.Trim(),
                                                       txt_post7.Text.Trim(), txt_post8.Text.Trim(), txt_post9.Text.Trim(), txt_post10.Text.Trim(), txt_post11.Text.Trim(), txt_post12.Text.Trim(),
                                                       txt_post13.Text.Trim(), txt_post14.Text.Trim(), txt_post15.Text.Trim(), txt_post16.Text.Trim(), txt_post17.Text.Trim(), txt_post18.Text.Trim(),
                                                       txt_post19.Text.Trim(), txt_post20.Text.Trim(), txt_post21.Text.Trim(), txt_post22.Text.Trim(), txt_post23.Text.Trim(), txt_post24.Text.Trim(), txt_post25.Text.Trim()

                                                       );
            }
            XtraMessageBox.Show("수정되었습니다...!   ", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            cleanpostDBUnit();
        }

        private void cmd_reflesh_Click(object sender, EventArgs e)
        {
            txt_month.Text   = "";
            txt_day1.Text    = "";
            txt_day2.Text    = "";
            txt_day3.Text    = "";
            txt_day4.Text    = "";
            txt_day5.Text    = "";
            txt_day6.Text    = "";
            txt_day7.Text    = "";
            txt_day8.Text    = "";
            txt_day9.Text    = "";
            txt_day10.Text   = "";
            txt_day11.Text   = "";
            txt_day12.Text   = "";
            txt_day13.Text   = "";
            txt_day14.Text   = "";
            txt_day15.Text   = "";
            txt_day16.Text   = "";
            txt_day17.Text   = "";
            txt_day18.Text   = "";
            txt_day19.Text   = "";
            txt_day20.Text   = "";
            txt_day21.Text   = "";
            txt_day22.Text   = "";
            txt_day23.Text   = "";
            txt_day24.Text   = "";
            txt_day25.Text   = "";
            txt_clean1.Text  = "";
            txt_clean2.Text  = "";
            txt_clean3.Text  = "";
            txt_clean4.Text  = "";
            txt_clean5.Text  = "";
            txt_clean6.Text  = "";
            txt_clean7.Text  = "";
            txt_clean8.Text  = "";
            txt_clean9.Text  = "";
            txt_clean10.Text = "";
            txt_clean11.Text = "";
            txt_clean12.Text = "";
            txt_clean13.Text = "";
            txt_clean14.Text = "";
            txt_clean15.Text = "";
            txt_clean16.Text = "";
            txt_clean17.Text = "";
            txt_clean18.Text = "";
            txt_clean19.Text = "";
            txt_clean20.Text = "";
            txt_clean21.Text = "";
            txt_clean22.Text = "";
            txt_clean23.Text = "";
            txt_clean24.Text = "";
            txt_clean25.Text = "";
            txt_post1.Text   = "";
            txt_post2.Text   = "";
            txt_post3.Text   = "";
            txt_post4.Text   = "";
            txt_post5.Text   = "";
            txt_post6.Text   = "";
            txt_post7.Text   = "";
            txt_post8.Text   = "";
            txt_post9.Text   = "";
            txt_post10.Text  = "";
            txt_post11.Text  = "";
            txt_post12.Text  = "";
            txt_post13.Text  = "";
            txt_post14.Text  = "";
            txt_post15.Text  = "";
            txt_post16.Text  = "";
            txt_post17.Text  = "";
            txt_post18.Text  = "";
            txt_post19.Text  = "";
            txt_post20.Text  = "";
            txt_post21.Text  = "";
            txt_post22.Text  = "";
            txt_post23.Text  = "";
            txt_post24.Text  = "";
            txt_post25.Text  = "";
        }



        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //===== Quotation Print
            FormanCleanPost rp = new FormanCleanPost();
            ReportPrintTool rt = new ReportPrintTool(rp);

            rp.rp_month.Text = txt_month.Text.ToString().Trim();

            rp.rp_day1.Text    = txt_day1.Text.ToString().Trim();
            rp.rp_day2.Text    = txt_day2.Text.ToString().Trim();
            rp.rp_day3.Text    = txt_day3.Text.ToString().Trim();
            rp.rp_day4.Text    = txt_day4.Text.ToString().Trim();
            rp.rp_day5.Text    = txt_day5.Text.ToString().Trim();
            rp.rp_day6.Text    = txt_day6.Text.ToString().Trim();
            rp.rp_day7.Text    = txt_day7.Text.ToString().Trim();
            rp.rp_day8.Text    = txt_day8.Text.ToString().Trim();
            rp.rp_day9.Text    = txt_day9.Text.ToString().Trim();
            rp.rp_day10.Text   = txt_day10.Text.ToString().Trim();
            rp.rp_day11.Text   = txt_day11.Text.ToString().Trim();
            rp.rp_day12.Text   = txt_day12.Text.ToString().Trim();
            rp.rp_day13.Text   = txt_day13.Text.ToString().Trim();
            rp.rp_day14.Text   = txt_day14.Text.ToString().Trim();
            rp.rp_day15.Text   = txt_day15.Text.ToString().Trim();
            rp.rp_day16.Text   = txt_day16.Text.ToString().Trim();
            rp.rp_day17.Text   = txt_day17.Text.ToString().Trim();
            rp.rp_day18.Text   = txt_day18.Text.ToString().Trim();
            rp.rp_day19.Text   = txt_day19.Text.ToString().Trim();
            rp.rp_day20.Text   = txt_day20.Text.ToString().Trim();
            rp.rp_day21.Text   = txt_day21.Text.ToString().Trim();
            rp.rp_day22.Text   = txt_day22.Text.ToString().Trim();
            rp.rp_day23.Text   = txt_day23.Text.ToString().Trim();
            rp.rp_day24.Text   = txt_day24.Text.ToString().Trim();
            rp.rp_day25.Text   = txt_day25.Text.ToString().Trim();

            rp.rp_clean1.Text  = txt_clean1.Text.ToString().Trim();
            rp.rp_clean2.Text  = txt_clean2.Text.ToString().Trim();
            rp.rp_clean3.Text  = txt_clean3.Text.ToString().Trim();
            rp.rp_clean4.Text  = txt_clean4.Text.ToString().Trim();
            rp.rp_clean5.Text  = txt_clean5.Text.ToString().Trim();
            rp.rp_clean6.Text  = txt_clean6.Text.ToString().Trim();
            rp.rp_clean7.Text  = txt_clean7.Text.ToString().Trim();
            rp.rp_clean8.Text  = txt_clean8.Text.ToString().Trim();
            rp.rp_clean9.Text  = txt_clean9.Text.ToString().Trim();
            rp.rp_clean10.Text = txt_clean10.Text.ToString().Trim();
            rp.rp_clean11.Text = txt_clean11.Text.ToString().Trim();
            rp.rp_clean12.Text = txt_clean12.Text.ToString().Trim();
            rp.rp_clean13.Text = txt_clean13.Text.ToString().Trim();
            rp.rp_clean14.Text = txt_clean14.Text.ToString().Trim();
            rp.rp_clean15.Text = txt_clean15.Text.ToString().Trim();
            rp.rp_clean16.Text = txt_clean16.Text.ToString().Trim();
            rp.rp_clean17.Text = txt_clean17.Text.ToString().Trim();
            rp.rp_clean18.Text = txt_clean18.Text.ToString().Trim();
            rp.rp_clean19.Text = txt_clean19.Text.ToString().Trim();
            rp.rp_clean20.Text = txt_clean20.Text.ToString().Trim();
            rp.rp_clean21.Text = txt_clean21.Text.ToString().Trim();
            rp.rp_clean22.Text = txt_clean22.Text.ToString().Trim();
            rp.rp_clean23.Text = txt_clean23.Text.ToString().Trim();
            rp.rp_clean24.Text = txt_clean24.Text.ToString().Trim();
            rp.rp_clean25.Text = txt_clean25.Text.ToString().Trim();

            rp.rp_post1.Text  = txt_post1.Text.ToString().Trim();
            rp.rp_post2.Text  = txt_post2.Text.ToString().Trim();
            rp.rp_post3.Text  = txt_post3.Text.ToString().Trim();
            rp.rp_post4.Text  = txt_post4.Text.ToString().Trim();
            rp.rp_post5.Text  = txt_post5.Text.ToString().Trim();
            rp.rp_post6.Text  = txt_post6.Text.ToString().Trim();
            rp.rp_post7.Text  = txt_post7.Text.ToString().Trim();
            rp.rp_post8.Text  = txt_post8.Text.ToString().Trim();
            rp.rp_post9.Text  = txt_post9.Text.ToString().Trim();
            rp.rp_post10.Text = txt_post10.Text.ToString().Trim();
            rp.rp_post11.Text = txt_post11.Text.ToString().Trim();
            rp.rp_post12.Text = txt_post12.Text.ToString().Trim();
            rp.rp_post13.Text = txt_post13.Text.ToString().Trim();
            rp.rp_post14.Text = txt_post14.Text.ToString().Trim();
            rp.rp_post15.Text = txt_post15.Text.ToString().Trim();
            rp.rp_post16.Text = txt_post16.Text.ToString().Trim();
            rp.rp_post17.Text = txt_post17.Text.ToString().Trim();
            rp.rp_post18.Text = txt_post18.Text.ToString().Trim();
            rp.rp_post19.Text = txt_post19.Text.ToString().Trim();
            rp.rp_post20.Text = txt_post20.Text.ToString().Trim();
            rp.rp_post21.Text = txt_post21.Text.ToString().Trim();
            rp.rp_post22.Text = txt_post22.Text.ToString().Trim();
            rp.rp_post23.Text = txt_post23.Text.ToString().Trim();
            rp.rp_post24.Text = txt_post24.Text.ToString().Trim();
            rp.rp_post25.Text = txt_post25.Text.ToString().Trim();

            rt.ShowPreview();
        }

        private void btn_notice_search_Click(object sender, EventArgs e)
        {
            string sdeft = "";
            if (Common.comVarUserDEPT == "해외영업팀")
            {
                sdeft = "0";
            }
            else if (Common.comVarUserDEPT == "영업팀")
            {
                sdeft = "1";
            }
            else if (Common.comVarUserDEPT == "해운수입팀")
            {
                sdeft = "2";
            }
            else if (Common.comVarUserDEPT == "관리팀")
            {
                sdeft = "3";
            }
            else if (Common.comVarUserDEPT == "항공팀")
            {
                sdeft = "4";
            }
            else if (Common.comVarUserDEPT == "통관팀")
            {
                sdeft = "5";
            }
            else if (Common.comVarUserDEPT == "해운수출팀")
            {
                sdeft = "6";
            }
            else if (Common.comVarUserDEPT == "전산팀")
            {
                sdeft = "7";
            }
            else if (Common.comVarUserDEPT == "임원")
            {
                sdeft = "8";
            }
            else if (Common.comVarUserDEPT == "대리점")
            {
                sdeft = "9";
            }
            int iRowHandle = 0;
            SqlDataReader dr_1;

            _tbl_GongGI.Clear();
            grd_gonggi.DataSource = null;
            grd_gonggi.DataSource = _tbl_GongGI;
            dr_1 = f_co_member.Get_Gonggi(dateEdit1.Text, dateEdit2.Text, sdeft);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {

                    grd_gonggi_Viewer.AddNewRow();
                    iRowHandle = grd_gonggi_Viewer.GetRowHandle(grd_gonggi_Viewer.DataRowCount);

                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_code", dr_1["sNotiCode"].ToString().Trim());
                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_import", dr_1["sPriority"].ToString().Trim());
                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_date", Convert.ToDateTime(dr_1["sDate"]).ToString("yyyy-MM-dd"));
                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_subject", dr_1["sSubject"].ToString());
                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_note", dr_1["sNote"].ToString());
                    grd_gonggi_Viewer.SetRowCellValue(iRowHandle, "gg_write", dr_1["sWriter"].ToString());

                }
            }
            dr_1.Close();
            grd_gonggi_Viewer.RefreshData();
        }

        private void btn_Post_search_Click(object sender, EventArgs e)
        {
            int iRowHandle = 0;
            SqlDataReader dr_1;

            string sType = "";
            _tbl_Post.Clear();
            grd_post.DataSource = null;
            grd_post.DataSource = _tbl_Post;
            dr_1 = f_co_user.Get_Post(dateEdit1.Text, dateEdit2.Text);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_post_Viewer.AddNewRow();
                    iRowHandle = grd_post_Viewer.GetRowHandle(grd_post_Viewer.DataRowCount);

                    grd_post_Viewer.SetRowCellValue(iRowHandle, "post_code", dr_1["sNotiCode"].ToString().Trim());
                    grd_post_Viewer.SetRowCellValue(iRowHandle, "post_date", Convert.ToDateTime(dr_1["sDate"]).ToString("yyyy-MM-dd"));
                    grd_post_Viewer.SetRowCellValue(iRowHandle, "post_note", dr_1["sNote"].ToString());
                    grd_post_Viewer.SetRowCellValue(iRowHandle, "post_write", dr_1["sWriter"].ToString());
                    sType = dr_1["sOffCnt"].ToString().Trim();
                    if (sType=="0") 
                    {
                        sType = "우편";
                    }
                    else if (sType == "1")
                    {
                        sType = "연차";
                    }else if (sType=="2") 
                    {
                        sType = "기타";
                    }
                    else
                    {
                        sType = "공통";
                    }
                    grd_post_Viewer.SetRowCellValue(iRowHandle, "post_type", sType);
                    

                }
            }
            dr_1.Close();
            grd_post_Viewer.RefreshData();
        }
        private void btn_msg_Search_Click(object sender, EventArgs e)
        {
            int iRowHandle = 0;
            SqlDataReader dr_1;
            string sID = Common.comVarUserID.ToString();

            _tbl_Msg.Clear();
            grd_msg.DataSource = null;
            grd_msg.DataSource = _tbl_Msg;
            dr_1 = f_co_user.Get_Msg(dateEdit1.Text, dateEdit2.Text,sID);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_msg_Viewer.AddNewRow();
                    iRowHandle = grd_msg_Viewer.GetRowHandle(grd_msg_Viewer.DataRowCount);

                    grd_msg_Viewer.SetRowCellValue(iRowHandle, "msg_code", dr_1["sNotiCode"].ToString().Trim());
                    grd_msg_Viewer.SetRowCellValue(iRowHandle, "msg_date", Convert.ToDateTime(dr_1["sDate"]).ToString("yyyy-MM-dd"));
                    grd_msg_Viewer.SetRowCellValue(iRowHandle, "msg_note", dr_1["sNote"].ToString());
                    grd_msg_Viewer.SetRowCellValue(iRowHandle, "msg_write", dr_1["sWriter"].ToString());



                }
            }
            dr_1.Close();
            grd_msg_Viewer.RefreshData();
        }
        private void btn_rest_search_Click(object sender, EventArgs e)
        {

            int iRowHandle = 0;
            SqlDataReader dr_1;

            _tbl_Rest.Clear();
            grd_rest.DataSource = null;
            grd_rest.DataSource = _tbl_Rest;

            if ((Common.comVarUserID == "SBJ" || Common.comVarUserID == "SMS" || Common.comVarUserID == "DEV" || Common.comVarUserID == "LYS" || Common.comVarUserID == "ASM" || Common.comVarUserID == "LSH" || Common.comVarUserID == "PJK"))
            {
                dr_1 = f_co_user.Get_Rest(dateEdit1.Text, dateEdit2.Text, "");
            }
            else if (Common.comVarUserID == "JBO")
            {
                dr_1 = f_co_user.Get_Rest(dateEdit1.Text, dateEdit2.Text, "SELECT USER_ID FROM F_CO_USER WHERE dept_id2='30' AND stop_user='N' ");
            }
            else
            {
                dr_1 = f_co_user.Get_Rest(dateEdit1.Text, dateEdit2.Text, "'" + Common.comVarUserID.ToString().Trim() + "'");
            }

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {

                    grd_rest_Viewer.AddNewRow();
                    iRowHandle = grd_rest_Viewer.GetRowHandle(grd_rest_Viewer.DataRowCount);

                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_code", dr_1["sNotiCode"].ToString().Trim());
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_type", dr_1["sPriority"].ToString().Trim());
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_sdate", Convert.ToDateTime(dr_1["sStartDate"]).ToString("yyyy-MM-dd"));
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_edate", Convert.ToDateTime(dr_1["sEndDate"]).ToString("yyyy-MM-dd"));
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_cnt", dr_1["sOffCnt"].ToString());
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_time", dr_1["sOffTime"].ToString());
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_write", dr_1["sWriter"].ToString());
                    grd_rest_Viewer.SetRowCellValue(iRowHandle, "rest_sign", dr_1["sCEOsign"].ToString().Trim());



                }
            }
            dr_1.Close();
            grd_rest_Viewer.RefreshData();
        }
        private void IBUnit()
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr_1 = null;

                string c_month = cbmonth.Text.Trim().Replace("월", "").PadLeft(2, '0'); 

                string sCode = "";
                string sName = "";
                decimal pm_tt;


                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                _tbl_IB.Clear();
                IB_Grid.DataSource = null;
                IB_Grid.DataSource = _tbl_IB;
                IB_View.ClearSorting();
                dr_1 = f_co_performance.Get_USER(cbyear.Text.Trim(), "35", c_month,"");
                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        IB_View.AddNewRow();
                        iRowHandle = IB_View.GetRowHandle(IB_View.DataRowCount);

                        sName = dr_1["pm_name"].ToString().Trim().Replace(",", "");
                        sCode = dr_1["psname"].ToString().Trim().Replace(",", "");
                        pm_tt = Convert.ToDecimal(dr_1["pm_tt"].ToString().Trim());
                        IB_View.SetRowCellValue(iRowHandle, IB_View.Columns["r_IBPS"], sCode.ToString().Trim());
                        IB_View.SetRowCellValue(iRowHandle, IB_View.Columns["r_IBName"], sName.ToString().Trim());
                        IB_View.SetRowCellValue(iRowHandle, IB_View.Columns["r_IBTotal"], pm_tt);
                        Application.DoEvents();
                    }
                }
                dr_1.Close();
                IB_View.RefreshData();
                IB_View.UpdateSummary();

                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }
        }
        private void FreeUnit()
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr_1 = null;

                string c_month = cbmonth.Text.Trim().Replace("월", "").PadLeft(2, '0');
                string sCode = "";
                string sName = "";
                decimal pm_tt;





                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                _tbl_FREE.Clear();
                FREE_Grid.DataSource = null;
                FREE_Grid.DataSource = _tbl_FREE;
                FREE_View.ClearSorting();
                dr_1 = f_co_performance.Get_USER(cbyear.Text.Trim(), "30", c_month,"30");
                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        FREE_View.AddNewRow();
                        iRowHandle = FREE_View.GetRowHandle(FREE_View.DataRowCount);

                        sName = dr_1["pm_name"].ToString().Trim().Replace(",", "");
                        sCode = dr_1["psname"].ToString().Trim().Replace(",", "");
                        pm_tt = Convert.ToDecimal(dr_1["pm_tt"].ToString().Trim());
                        FREE_View.SetRowCellValue(iRowHandle, FREE_View.Columns["r_FREEPS"], sCode.ToString().Trim());
                        FREE_View.SetRowCellValue(iRowHandle, FREE_View.Columns["r_FREEName"], sName.ToString().Trim());
                        FREE_View.SetRowCellValue(iRowHandle, FREE_View.Columns["r_FREETotal"], pm_tt);
                        Application.DoEvents();
                    }
                }
                dr_1.Close();
                FREE_View.RefreshData();
                FREE_View.UpdateSummary();

                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }
        }
        private void AIRUnit()
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr_1 = null;

                string c_month = cbmonth.Text.Trim().Replace("월", "").PadLeft(2, '0');
                string sCode = "";
                string sName = "";
                decimal pm_tt  ;





                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                _tbl_AIR.Clear();
                AIR_Grid.DataSource = null;
                AIR_Grid.DataSource = _tbl_AIR;
                AIR_View.ClearSorting();
                dr_1 = f_co_performance.Get_USER(cbyear.Text.Trim(), "40",c_month,"");
                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        AIR_View.AddNewRow();
                        iRowHandle = AIR_View.GetRowHandle(AIR_View.DataRowCount);

                        sName = dr_1["pm_name"].ToString().Trim().Replace(",", "");
                        sCode = dr_1["psname"].ToString().Trim().Replace(",", "");
                        pm_tt = Convert.ToDecimal(dr_1["pm_tt"].ToString().Trim());
                        AIR_View.SetRowCellValue(iRowHandle, AIR_View.Columns["r_AIRPS"], sCode.ToString().Trim());
                        AIR_View.SetRowCellValue(iRowHandle, AIR_View.Columns["r_AIRName"], sName.ToString().Trim());
                        AIR_View.SetRowCellValue(iRowHandle, AIR_View.Columns["r_AIRTotal"], pm_tt);
                        Application.DoEvents();
                    }
                }
                dr_1.Close();
                AIR_View.RefreshData();
                AIR_View.UpdateSummary();

                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }
        }
        private void NomiUnit()
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr_1 = null;

                string c_month = cbmonth.Text.Trim().Replace("월", "").PadLeft(2, '0');
                string sCode = "";
                string sName = "";
                decimal pm_tt;





                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                _tbl_NOMI.Clear();
                NOMI_Grid.DataSource = null;
                NOMI_Grid.DataSource = _tbl_NOMI;
                NOMI_View.ClearSorting();
                dr_1 = f_co_performance.Get_USER(cbyear.Text.Trim(), "30", c_month,"20");
                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        NOMI_View.AddNewRow();
                        iRowHandle = NOMI_View.GetRowHandle(NOMI_View.DataRowCount);

                        sName = dr_1["pm_name"].ToString().Trim().Replace(",", "");
                        sCode = dr_1["psname"].ToString().Trim().Replace(",", "");
                        pm_tt = Convert.ToDecimal(dr_1["pm_tt"].ToString().Trim());
                        NOMI_View.SetRowCellValue(iRowHandle, NOMI_View.Columns["r_NOMIPS"], sCode.ToString().Trim());
                        NOMI_View.SetRowCellValue(iRowHandle, NOMI_View.Columns["r_NOMIName"], sName.ToString().Trim());
                        NOMI_View.SetRowCellValue(iRowHandle, NOMI_View.Columns["r_NOMITotal"], pm_tt);
                        Application.DoEvents();
                    }
                }
                dr_1.Close();

                NOMI_View.RefreshData();
                NOMI_View.UpdateSummary();

                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }
        }
        private void PmUnit(string sType)
        {
            try
            {
                int iRowHandle;
                SqlDataReader dr_1 = null;
                

                string sCode = "";
                string sName = "";

                string sdept = "0";
 
                


                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);
                
                _tbl_Performance.Clear();
                grd_performance.DataSource = null;
                grd_performance.DataSource = _tbl_Performance;
                grd_performance_View.ClearSorting();

                dr_1 = f_co_performance.Get_USER( cbyear.Text.Trim(), "","","");
                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_performance_View.AddNewRow();
                        iRowHandle = grd_performance_View.GetRowHandle(grd_performance_View.DataRowCount);

                        sName  = dr_1["pm_name"].ToString().Trim().Replace(",", "");
                        sCode  = dr_1["pm_code"].ToString().Trim().Replace(",", "");
                        sdept  = dr_1["pm_team"].ToString().Trim().Replace(",", "");
                        decimal month1 = Convert.ToDecimal(dr_1["month_1"].ToString().Trim());
                        decimal month2 = Convert.ToDecimal(dr_1["month_2"].ToString().Trim());
                        decimal month3 = Convert.ToDecimal(dr_1["month_3"].ToString().Trim());
                        decimal month4 = Convert.ToDecimal(dr_1["month_4"].ToString().Trim());
                        decimal month5 = Convert.ToDecimal(dr_1["month_5"].ToString().Trim());
                        decimal month6 = Convert.ToDecimal(dr_1["month_6"].ToString().Trim());
                        decimal month7 = Convert.ToDecimal(dr_1["month_7"].ToString().Trim());
                        decimal month8 = Convert.ToDecimal(dr_1["month_8"].ToString().Trim());
                        decimal month9 = Convert.ToDecimal(dr_1["month_9"].ToString().Trim());
                        decimal month10 = Convert.ToDecimal(dr_1["month_10"].ToString().Trim());
                        decimal month11 = Convert.ToDecimal(dr_1["month_11"].ToString());
                        decimal month12 = Convert.ToDecimal(dr_1["month_12"].ToString());
                        decimal pm_tt = Convert.ToDecimal(dr_1["pm_tt"].ToString().Trim());
                       


                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["pm_code"], sCode.ToString().Trim());
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["pm_name"], sName.ToString().Trim());
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["pm_team"], sdept.ToString().Trim());
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_1"], month1);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_2"], month2);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_3"], month3);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_4"], month4);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_5"], month5);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_6"], month6);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_7"], month7);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_8"], month8);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_9"], month9);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_10"], month10);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_11"], month11);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["month_12"], month12);
                        grd_performance_View.SetRowCellValue(iRowHandle, grd_performance_View.Columns["pm_tt"], pm_tt);
                        
                        Application.DoEvents();
                    }
                }
                dr_1.Close();
                grd_performance_View.ClearSorting();
                grd_performance_View.RefreshData();
                grd_performance_View.UpdateSummary();
                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }
            
        }
        private void OffUnit(string sType)
        {
            try
            {


                int iRowHandle;
                SqlDataReader dr_1 = null;
                SqlDataReader dr_2 = null;

                string sCode   = "";
                string sName   = "";
                string sStart  = "";
                string sDay    = "";
                string sOrg    = "0";
                string sOrgadd = "0";
                double sCnt    = 0.0;
                double sUnuse  = 0.0;

                string[] sAll = new string[13];
                string[] sHalf = new string[13];


                for (int i = 0; i < 13; i++)
                {
                    sAll[i] = "";
                    sHalf[i] = "";
                }


                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false);

                if (sType=="USER")
                {
                    if ((Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "LYS" || Common.comVarUserID == "SMS" || Common.comVarUserID == "ASM" || Common.comVarUserID == "PJK"))
                    {
                        dr_1 = f_co_user.Get_USER_OFF("", combo_year.Text.Trim(), "");
                    }
                    else
                    {
                        dr_1 = f_co_user.Get_USER_OFF(Common.comVarUserID, combo_year.Text.Trim(), Common.comVarUserDEPT);
                    }
                }
                else
                {
                    if ((Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "LYS" || Common.comVarUserID == "SMS" || Common.comVarUserID == "ASM" || Common.comVarUserID == "PJK"))
                    {
                        dr_1 = f_co_user.Get_NO_USER_OFF("", combo_year.Text.Trim(), "");
                    }
                }
               

                _tbl_OFF.Clear();
                gridcontrol.DataSource = null;
                gridcontrol.DataSource = _tbl_OFF;
                grd_Off_Viewer.ClearSorting();


                if (dr_1 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_Off_Viewer.AddNewRow();
                        iRowHandle = grd_Off_Viewer.GetRowHandle(grd_Off_Viewer.DataRowCount);

                        sCode  = dr_1["user_id"].ToString().Trim().Replace(",", "");
                        sName  = dr_1["user_kname"].ToString().Trim().Replace(",", "");
                        sStart = Common.convert_8_DateTime(dr_1["w_dt"].ToString().Trim().Replace(",", ""));
                        // 현재 날짜를 가져옵니다
                        DateTime currentDate = DateTime.Now;
                        DateTime startDate; // 선언
                        bool isValidDate = DateTime.TryParseExact(sStart, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out startDate);

                        int years  = 0;
                        int months = 0;
                        int days   = 0;
                        if (isValidDate)
                        {
                            // 두 날짜 사이의 차이를 계산
                            years = currentDate.Year - startDate.Year;
                            months = currentDate.Month - startDate.Month;
                            days = currentDate.Day - startDate.Day;

                            // 월과 일 보정
                            if (days < 0)
                            {
                                months--;
                                // 이전 월의 일 수를 사용하여 일수를 보정
                                int previousMonth = currentDate.Month - 1;

                                if (previousMonth == 0) // 1월에서 이전 월로 넘어가는 경우
                                {
                                    previousMonth = 12;
                                    currentDate = currentDate.AddYears(-1);
                                }

                                days += DateTime.DaysInMonth(currentDate.Year, previousMonth);
                            }

                            if (months < 0)
                            {
                                years--;
                                months += 12;
                            }
                        }
                        sDay = years.ToString() + "년 " + months.ToString() + "개월 " + days.ToString() + "일";

                        sOrg = dr_1["sAllCnt"].ToString().Trim().Replace(",", "");
                        if (sOrg == "") sOrg = "0";

                        sOrgadd = dr_1["sAddCnt"].ToString().Trim().Replace(",", "");
                        if (sOrgadd == "") sOrgadd = "0";

                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_code"], sCode.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_name"], sName.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_start"], sStart.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_day"], sDay.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_org"], sOrg.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_orgadd"], sOrgadd.ToString().Trim());

                        // 초기화 
                        sCnt = 0.0;
                        sUnuse = 0.0;
                        for (int i = 0; i < 13; i++)
                        {
                            sAll[i] = "";
                            sHalf[i] = "";
                        }

                        dr_2 = f_co_user.Get_USER_OFF_Month(combo_year.Text.Trim(), sCode);
                        if (dr_2 == null) { Cursor.Current = Cursors.WaitCursor; Application.DoEvents(); return; }
                        if (dr_2.HasRows)
                        {
                            while (dr_2.Read())
                            {
                                int month = int.Parse(dr_2["sMonth"].ToString().Trim());

                                if (dr_2["sYearOFF"].ToString().Trim() != "0")
                                {
                                    sAll[month] = dr_2["sYearOFF"].ToString().Trim();
                                    sCnt = sCnt + double.Parse(dr_2["sYearOFF"].ToString().Trim());
                                }
                                if (dr_2["sHalfYearOFF"].ToString().Trim() != "0")
                                {
                                    sHalf[month] = dr_2["sHalfYearOFF"].ToString().Trim();
                                    sCnt = sCnt + double.Parse(dr_2["sHalfYearOFF"].ToString().Trim());
                                }

                            }
                        }
                        sUnuse = (double.Parse(sOrg) + double.Parse(sOrgadd)) - sCnt;


                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all1"], sAll[1].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all2"], sAll[2].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all3"], sAll[3].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all4"], sAll[4].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all5"], sAll[5].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all6"], sAll[6].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all7"], sAll[7].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all8"], sAll[8].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all9"], sAll[9].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all10"], sAll[10].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all11"], sAll[11].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_all12"], sAll[12].ToString().Trim());

                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half1"], sHalf[1].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half2"], sHalf[2].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half3"], sHalf[3].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half4"], sHalf[4].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half5"], sHalf[5].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half6"], sHalf[6].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half7"], sHalf[7].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half8"], sHalf[8].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half9"], sHalf[9].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half10"], sHalf[10].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half11"], sHalf[11].ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_half12"], sHalf[12].ToString().Trim());

                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_cnt"], sCnt.ToString().Trim());
                        grd_Off_Viewer.SetRowCellValue(iRowHandle, grd_Off_Viewer.Columns["off_unuse"], sUnuse.ToString().Trim());
                        Application.DoEvents();
                    }
                }
                dr_1.Close();
                grd_Off_Viewer.RefreshData();

                //=====
                SplashScreenManager.CloseForm(false);
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            catch
            {
                SplashScreenManager.CloseForm(false);
                return;
            }


        }



        private void grd_Off_Viewer_CustomDrawRowIndicator(object sender, RowIndicatorCustomDrawEventArgs e)
        {
            StringFormat s = new StringFormat();
            s.Alignment = StringAlignment.Near;
            s.LineAlignment = StringAlignment.Near;
            e.Appearance.DrawString(e.Cache, "     No Data...!", e.Bounds, e.Appearance.GetForeBrush(e.Cache), s);
        }

        private void btn_off_print_Click(object sender, EventArgs e)
        {
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            try
            {
                cmd_Make_Excel_Click(grd_Off_Viewer, "연차관리_" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));
            }
            catch
            {

            }

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }


        public static void cmd_Make_Excel_Click(DevExpress.XtraGrid.Views.BandedGrid.BandedGridView grd_Viewer, string sName)
        {
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter   = "*.xlsx|*.xlsx";
            dlg.FileName = sName;
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_Viewer.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        public static void VerifyFileProduced(string fileName, string TypeFile)
        {
            //=====
            FileInfo fileInfo = new FileInfo(fileName);
            if (fileInfo.Exists)
            {
                MessageBox.Show("Excel File completed...! ", "Data Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Data Not Saved", "File Not Saved", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btn_off_save_Click(object sender, EventArgs e)
        {
            //       txt_offcnt.Text   = f_co_user.Get_USER_OFF_CNT(Common.comVarUserID.ToString().Trim());

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            try
            {
                int iRowHandle  = 0;
                int Check_Count = 0;
                int result;
                string sCode   = "";
                string sCnt    = "0";
                string sCntadd = "0";

                for (int i = 0; i <= grd_Off_Viewer.DataRowCount - 1; i++)
                {
                    //=====
                    iRowHandle = grd_Off_Viewer.GetRowHandle(i);
                    sCode = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_code").ToString().Trim();
                    sCnt = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_org").ToString().Trim();
                    sCntadd = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_orgadd").ToString().Trim();

                    if (sCode != "")
                    {
                        if (int.TryParse(sCnt, out result))
                        {
                            f_co_user.USER_OFF_CNT_UPDATE(sCode.Trim(), sCnt.Trim(), sCntadd.Trim(), combo_year.Text.Trim());
                        }
                        else
                        {
                        }

                    }

                }

            }
            catch
            {

                XtraMessageBox.Show("Update Error...!(Date or Qty)", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }


            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            OffUnit("USER");
            XtraMessageBox.Show("저장 완료...!", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.None);

            return;

        }

        private void cmd_refresh_Click(object sender, EventArgs e)
        {
            cleanpostDBUnit();
        }

        private void grd_gonggi_DoubleClick(object sender, EventArgs e)
        {
            string sCode = "";

            int rowHandle   = grd_gonggi_Viewer.FocusedRowHandle;
            int columnIndex = grd_gonggi_Viewer.FocusedColumn.VisibleIndex;

            if (rowHandle >= 0)
            {
                sCode = grd_gonggi_Viewer.GetRowCellValue(rowHandle, gg_code).ToString().ToUpper().Trim();
            }

            if (sCode == "") return;

            frmForman_pop_gonggi_v pop_gg = new frmForman_pop_gonggi_v(sCode);

            pop_gg.StartPosition = FormStartPosition.CenterScreen;
            pop_gg.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result = pop_gg.ShowDialog(this);



            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }

        private void btn_search_Click(object sender, EventArgs e)
        {
            btn_notice_search_Click(null, null);
            btn_Post_search_Click(null, null);
            btn_rest_search_Click(null, null);
            btn_msg_Search_Click(null, null);
            postcleanUnit();

        }

        private void grd_post_DoubleClick(object sender, EventArgs e)
        {
            string sCode = "";

            int rowHandle   = grd_post_Viewer.FocusedRowHandle;
            int columnIndex = grd_post_Viewer.FocusedColumn.VisibleIndex;

            if (rowHandle >= 0)
            {
                sCode = grd_post_Viewer.GetRowCellValue(rowHandle, post_code).ToString().ToUpper().Trim();

            }

            if (sCode == "") return;

            frmForman_pop_post pop_post = new frmForman_pop_post(sCode);

            pop_post.StartPosition   = FormStartPosition.CenterScreen;
            pop_post.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result      = pop_post.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }
        private void grd_Msg_DoubleClick(object sender, EventArgs e)
        {
            string sCode = "";

            int rowHandle = grd_msg_Viewer.FocusedRowHandle;
            int columnIndex = grd_msg_Viewer.FocusedColumn.VisibleIndex;

            if (rowHandle >= 0)
            {
                sCode = grd_msg_Viewer.GetRowCellValue(rowHandle, msg_code).ToString().ToUpper().Trim();

            }

            if (sCode == "") return;

            frmForman_pop_msg pop_msg = new frmForman_pop_msg(sCode);

            pop_msg.StartPosition = FormStartPosition.CenterScreen;
            pop_msg.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result = pop_msg.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }

        private void btn_rest_sign_Click(object sender, EventArgs e)
        {
            string sCode   = "";
            string sSign   = "";
            string sResult = "";
            int[] selectedRowHandles = grd_rest_Viewer.GetSelectedRows();


            int rowHandle = grd_rest_Viewer.FocusedRowHandle;
            int columnIndex = grd_rest_Viewer.FocusedColumn.VisibleIndex;

            if (rowHandle >= 0)
            {
                sCode = grd_rest_Viewer.GetRowCellValue(rowHandle, rest_code).ToString().ToUpper().Trim();
                sSign = grd_rest_Viewer.GetRowCellValue(rowHandle, rest_sign).ToString().ToUpper().Trim();

                if (sCode != "")
                {
                    try
                    {
                        sResult = f_om_notics.update_FORMAN_Sign(sCode, sSign);
                    }
                    catch
                    {

                    }
                }
            }


            btn_rest_search_Click(null, null);
        }

        private void grd_rest_DoubleClick(object sender, EventArgs e)
        {
            string sCode = "";

            int rowHandle   = grd_rest_Viewer.FocusedRowHandle;
            int columnIndex = grd_rest_Viewer.FocusedColumn.VisibleIndex;

            if (rowHandle >= 0)
            {
                sCode = grd_rest_Viewer.GetRowCellValue(rowHandle, rest_code).ToString().ToUpper().Trim();
            }

            if (sCode == "") return;

            frmForman_pop_rest pop_rest = new frmForman_pop_rest(sCode);

            pop_rest.StartPosition = FormStartPosition.CenterScreen;
            pop_rest.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result = pop_rest.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }

        private void combo_year_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                OffUnit("USER");
            }
            catch
            {

            }
        }

        private void grd_Off_Viewer_DoubleClick(object sender, EventArgs e)
        {
            int iRowHandle;
            string sUserID    = "";
            string sName      = "";
            string sALLcnt    = "0";
            string sALLAddcnt = "0";
            string sUsedcnt   = "0";
            string sunUsedcnt = "0";

            //=====
            iRowHandle = grd_Off_Viewer.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                sUserID    = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_code").ToString().Trim();
                sName      = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_name").ToString().Trim();
                sALLcnt    = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_org").ToString().Trim();
                sALLAddcnt = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_orgadd").ToString().Trim();
                sUsedcnt   = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_cnt").ToString().Trim();
                sunUsedcnt = grd_Off_Viewer.GetRowCellValue(iRowHandle, "off_unuse").ToString().Trim();
            }

            frmForman_pop_restDetail pop_restChk = new frmForman_pop_restDetail(sUserID, sName, sALLcnt, sALLAddcnt, sUsedcnt, sunUsedcnt, combo_year.Text.Trim());

            pop_restChk.StartPosition   = FormStartPosition.CenterScreen;
            pop_restChk.FormBorderStyle = FormBorderStyle.FixedDialog;
            DialogResult result         = pop_restChk.ShowDialog(this);

            if (result.ToString() == "Cancel")
            {
                btn_search_Click(null, null);
            }
            else
            {
                btn_search_Click(null, null);
            }
        }

        private void grd_Off_Viewer_ValidatingEditor(object sender, DevExpress.XtraEditors.Controls.BaseContainerValidateEditorEventArgs e)
        {
            GridView view = sender as GridView;

            if ((view.FocusedColumn.FieldName == "off_org" || view.FocusedColumn.FieldName == "off_orgadd"))
            {
                decimal result;
                if (!decimal.TryParse(e.Value as string, out result))
                {
                    e.Valid = false;
                }
            }
        }

        private void btn_excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter         = "*.xlsx|*.xlsx";
            dlg.FileName       = dateEdit1.Text.Trim() + "~" + dateEdit2.Text.Trim() + " 연차 리스트 " + DateTime.Now.ToString("yyyyMMdd_HHmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_rest_Viewer.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        private void grd_rest_Viewer_RowClick(object sender, RowClickEventArgs e)
        {
            GridView view = sender as GridView;
            if (view == null)
                return;

            // 선택된 행 인덱스 가져오기
            int[] selectedRows = view.GetSelectedRows();

            // 캘린더 초기화 (새로 추가된 날짜는 초기화되지 않으므로 기존 날짜에 추가함)
            monthCalendar1.RemoveAllBoldedDates(); // 이미 bold된 날짜들 초기화

            foreach (int rowHandle in selectedRows)
            {
                // 휴가 시작 날짜와 끝 날짜 가져오기
                string startDATE = view.GetRowCellValue(rowHandle, "rest_sdate").ToString();
                string endDate   = view.GetRowCellValue(rowHandle, "rest_edate").ToString();

                // 날짜를 DateTime으로 변환
                DateTime startDateTime;
                DateTime endDateTime;

                if (DateTime.TryParse(startDATE, out startDateTime) && DateTime.TryParse(endDate, out endDateTime))
                {
                    // 변환된 날짜를 캘린더에 추가
                    // 시작일부터 끝일 까지 날짜를 캘린더에 추가
                    for (DateTime date = startDateTime; date <= endDateTime; date = date.AddDays(1))
                    {
                        monthCalendar1.AddBoldedDate(date);  // 날짜를 Bold 처리
                    }

                    monthCalendar1.SetDate(startDateTime);
                    monthCalendar1.BackColor = Color.Red;
                    monthCalendar1.ForeColor = Color.White; // 텍스트 색상 변경
                }
                else
                {
                    Console.WriteLine("날짜 변환 실패");
                }
            }

            // 캘린더 업데이트
            monthCalendar1.UpdateBoldedDates();
        }
        private void textBox_TextChanged(object sender, EventArgs e)
        {
            double sum  = 0.0;           
            double sum2 = 0.0;
            GridView view = gridControl1.MainView as GridView;
            if (view != null)
            {
                // GridControl의 모든 행을 순회
                for (int i = 0; i < view.RowCount; i++)
                {
                    // g_cost1 값 가져오기
                    object costValue = view.GetRowCellValue(i, "g_cost1");
                    if (costValue != null && !string.IsNullOrWhiteSpace(costValue.ToString()))
                    {
                        double value;
                        if (double.TryParse(costValue.ToString().Replace(",", ""), out value))
                        {
                            sum += value; // 첫 번째 그룹 합계
                        }
                    }
                }
            }
            // 합산할 TextBox 배열
            
            
            TextBox[] textBoxes2 = { cost1, cost2, cost3, cost4, cost5, cost6, cost7, cost8, cost9, cost10 };


            foreach (TextBox tb2 in textBoxes2)
            {
                if (tb2 != null && !string.IsNullOrWhiteSpace(tb2.Text))
                {
                    double value;
                    if (double.TryParse(tb2.Text.Replace(",", ""), out value))
                    {
                        sum2 += value;
                    }
                }
            }


            // 합계를 TextBox에 표시


            
            if (tt_kcost4 != null) tt_kcost4.Text = sum2.ToString("N0");
        }
        private void textBox_Leave(object sender, EventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null && !string.IsNullOrWhiteSpace(tb.Text))
            {
                double value;
                if (double.TryParse(tb.Text.Replace(",", ""), out value))
                {
                    tb.TextChanged   -= textBox_TextChanged; // 이벤트 해제
                    tb.Text           = value.ToString("N0"); // 소수점 두 자리 형식 적용
                    tb.SelectionStart = tb.Text.Length; // 커서 위치 조정
                    tb.TextChanged   += textBox_TextChanged; // 이벤트 재연결
                }
            }
        }
        private void textBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsDigit(e.KeyChar) && e.KeyChar != (char)Keys.Back && e.KeyChar != '.')
            {
                e.Handled = true; // 입력 차단
                MessageBox.Show("숫자만 입력할 수 있습니다!", "입력 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 소수점(`.`)이 여러 번 입력되지 않도록 제한
            if (e.KeyChar == '.' && ((TextBox)sender).Text.Contains("."))
            {
                e.Handled = true; // 입력 차단
            }
        }
        private void textBox62_TextChanged(object sender, EventArgs e)
        {
            // 현재 커서 위치 저장
            int cursorPosition = cardnum1.SelectionStart;

            // 숫자만 추출
            string digitsOnly = new string(cardnum1.Text.Where(char.IsDigit).ToArray());
            if (digitsOnly.Length > 16)
            {
                digitsOnly = digitsOnly.Substring(0, 16); // 16자리까지만 유지
                MessageBox.Show("16자리까지만 입력 가능합니다!", "입력 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);

            }
            // 4자리마다 "-" 추가
            string formattedText = "";
            for (int i = 0; i < digitsOnly.Length; i++)
            {
                if (i > 0 && i % 4 == 0)
                    formattedText += "-";

                formattedText += digitsOnly[i];
            }

  
            cardnum1.TextChanged   -= textBox62_TextChanged;
            cardnum1.Text           = formattedText;
            cardnum1.SelectionStart = cursorPosition + (cardnum1.Text.Length - formattedText.Length + 1);
            cardnum1.TextChanged   += textBox62_TextChanged;
        }
        private void textBox88_TextChanged(object sender, EventArgs e)
        {
            int cursorPosition = cardnum2.SelectionStart;

            // 숫자만 추출
            string digitsOnly = new string(cardnum2.Text.Where(char.IsDigit).ToArray());
            if (digitsOnly.Length > 16)
            {
                digitsOnly = digitsOnly.Substring(0, 16); // 16자리까지만 유지
                MessageBox.Show("16자리까지만 입력 가능합니다!", "입력 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);

            }
            // 4자리마다 "-" 추가
            string formattedText = "";
            for (int i = 0; i < digitsOnly.Length; i++)
            {
                if (i > 0 && i % 4 == 0)
                    formattedText += "-";

                formattedText += digitsOnly[i];
            }

  
            cardnum2.TextChanged   -= textBox88_TextChanged;
            cardnum2.Text           = formattedText;
            cardnum2.SelectionStart = cursorPosition + (cardnum2.Text.Length - formattedText.Length + 1);
            cardnum2.TextChanged   += textBox88_TextChanged;
        }
        private void Report_Print_Button_Click(object sender, EventArgs e)
        {
            if (tabReport.SelectedTab == tabBefore)
            {

                make_rest_Print_PDF1("1");
            }
            else if (tabReport.SelectedTab == tabAfter)
            {
                make_rest_Print_PDF2("7");
            }



            else if (tabReport.SelectedTab == tabAdjust)
            {
                int rowCount = gridView5.RowCount;
                if (rowCount < 9)
                {
                    int rowsToAdd = 9 - rowCount;
                    for (int i = 0; i < rowsToAdd; i++)
                    {
                        _tbl_Report.Rows.Add(_tbl_Report.NewRow()); // 빈 행 추가
                    }
                }

                if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "국내")
                {
                    make_rest_Print_PDF3("3");
                }
                else if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "해외현금")
                {
                    make_rest_Print_PDF4("4");
                }
                else if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "해외신용카드")
                {
                    make_rest_Print_PDF5("5");
                }
            }

            else if (tabReport.SelectedTab == tabPay)
            {
                make_rest_Print_PDF6("6");
            }
            else if (tabReport.SelectedTab == tabServer)
            {
                make_rest_Print_PDF7("7");
            }
            else if (tabReport.SelectedTab == tabDraft)
            {
                make_rest_Print_PDF8("8");
            }

        }


        private void make_rest_Print_PDF1(string print)
        {
            string currentDate       = DateTime.Now.ToString("yyyy년MM월dd일");
            string StartDate         = dateEdit3.DateTime.ToString("yyyy-MM-dd");
            string EndDate           = dateEdit4.DateTime.ToString("yyyy-MM-dd");
            FormanRtReport rp        = new FormanRtReport();
            ReportPrintTool rt       = new ReportPrintTool(rp);
            rp.xrLabel_name.Text     = name_1.Text;
            rp.xrLabel_dept.Text     = dept_1.Text;
            rp.xrLabel_a.Text        = position_1.Text;
            rp.xrLabel_member.Text   = member_1.Text;
            rp.xrLabel_date.Text     = StartDate + " - " + EndDate;
            rp.xrLabel_location.Text = location_1.Text;
            rp.xrLabel_company.Text  = company_1.Text;
            rp.xrLabel_cost.Text     = cost_1.Text;
            rp.xr_pol_text.Text      = text_2.Text;
            rp.day.Text              = currentDate;
            rp.r_name.Text           = name_1.Text;

            rp.ShowPreview();



        }
        private void make_rest_Print_PDF2(string print)
        {
            string currentDate       = DateTime.Now.ToString("yyyy년MM월dd일");
            string StartDate         = dateEdit9.DateTime.ToString("yyyy-MM-dd");
            string EndDate           = dateEdit10.DateTime.ToString("yyyy-MM-dd");
            FormanRtReport2 rp       = new FormanRtReport2();
            ReportPrintTool rt       = new ReportPrintTool(rp);
            rp.xrLabel_name.Text     = name_6.Text;
            rp.xrLabel_dept.Text     = dept_6.Text;
            rp.xrLabel_a.Text        = position_6.Text;
            rp.xrLabel_member.Text   = member_3.Text;
            rp.xrLabel_date.Text     = StartDate + " - " + EndDate;
            rp.xrLabel_location.Text = location_3.Text;
            rp.xrLabel_company.Text  = company_3.Text;
            rp.xr_pol_text.Text      = text_3.Text;
            rp.day.Text              = currentDate;
            rp.r_name.Text           = name_6.Text;
            rp.ShowPreview();



        }
        private void make_rest_Print_PDF3(string print)
{
    string currentDate = DateTime.Now.ToString("yyyy년 MM월 dd일");
    string StartDate   = dateEdit8.DateTime.ToString("yyyy-MM-dd");
    string EndDate     = dateEdit7.DateTime.ToString("yyyy-MM-dd");

    FormanRtReport3 rp = new FormanRtReport3();
    
    //  데이터 바인딩
    rp.SetDataSource(_tbl_Report); 
    
    //  라벨 설정
    rp.xrLabel_name.Text     = name_2.Text;
    rp.xrLabel_dept.Text     = dept_2.Text;
    rp.xrLabel_a.Text        = position_2.Text;
    rp.xrLabel_member.Text   = member_2.Text;
    rp.xrLabel_date.Text     = StartDate + " - " + EndDate;
    rp.xrLabel_location.Text = location_2.Text;
    rp.xrLabel_company.Text  = company_2.Text;
    rp.total_cost.Text       = tt_kcost1.Text;
    rp.card_name.Text        = comboBox3.Text;
    rp.card_num.Text         = cardnum1.Text;
    rp.day.Text              = currentDate;
    rp.r_name.Text           = name_2.Text;

    rp.CreateDocument();

    ReportPrintTool rt = new ReportPrintTool(rp);
    rt.ShowPreview();
}
        private void make_rest_Print_PDF4(string print)
        {
            string currentDate = DateTime.Now.ToString("yyyy년MM월dd일");
            string StartDate   = dateEdit8.DateTime.ToString("yyyy-MM-dd");
            string EndDate     = dateEdit7.DateTime.ToString("yyyy-MM-dd");

            FormanRtReport4 rp = new FormanRtReport4();
            rp.SetDataSource(_tbl_Report); 
            rp.xrLabel_name.Text     = name_2.Text;
            rp.xrLabel_dept.Text     = dept_2.Text;
            rp.xrLabel_a.Text        = position_2.Text;
            rp.xrLabel_member.Text   = member_2.Text;
            rp.xrLabel_date.Text     = StartDate + " - " + EndDate;
            rp.xrLabel_location.Text = comboBox2.Text + "( " + location_2.Text + " )";
            rp.xrLabel_company.Text  = company_2.Text;
            rp.exchange.Text         = exchange.Text;
            rp.total_pay.Text        = pay.Text;
            rp.total_cost_k.Text     = tt_kcost2.Text;
            rp.total_cost_u.Text     = rp.total_pay.Text;
            rp.day.Text              = currentDate;
            rp.bill10.Text           = bill11.Text;
            rp.bill11.Text           = bill12.Text;
            rp.bill12.Text           = bill13.Text;
            rp.bill9.Text            = rp.bill11.Text;
            rp.r_name.Text           = name_2.Text;
 
            rp.CreateDocument();

            ReportPrintTool rt = new ReportPrintTool(rp);
            rt.ShowPreview();
        }
        private void make_rest_Print_PDF5(string print)
        {
            string currentDate = DateTime.Now.ToString("yyyy년MM월dd일");
            string StartDate   = dateEdit8.DateTime.ToString("yyyy-MM-dd");
            string EndDate     = dateEdit7.DateTime.ToString("yyyy-MM-dd");
            FormanRtReport5 rp = new FormanRtReport5();

            rp.SetDataSource(_tbl_Report); 

            rp.xrLabel_name.Text     = name_2.Text;
            rp.xrLabel_dept.Text     = dept_2.Text;
            rp.xrLabel_a.Text        = position_2.Text;
            rp.xrLabel_member.Text   = member_2.Text;
            rp.xrLabel_date.Text     = StartDate + " - " + EndDate;
            rp.xrLabel_location.Text = comboBox2.Text + "( " + location_2.Text + " )";
            rp.xrLabel_company.Text  = company_2.Text;
            rp.total_cost_k.Text     = tt_kcost1.Text;
            rp.total_cost_c.Text     = tt_exchange.Text;
            rp.card_name.Text        = comboBox3.Text;
            rp.card_num.Text         = cardnum1.Text;
            rp.day.Text              = currentDate;
            rp.bill11.Text           = bill10.Text;
            rp.r_name.Text           = name_2.Text;


            ReportPrintTool rt = new ReportPrintTool(rp);
            rt.ShowPreview();



        }
        private void make_rest_Print_PDF6(string print)
        {
            string currentDate   = DateTime.Now.ToString("yyyy년MM월dd일");
            FormanRtReport6 rp   = new FormanRtReport6();
            ReportPrintTool rt   = new ReportPrintTool(rp);
            rp.xrLabel_name.Text = name_3.Text;
            rp.xrLabel_dept.Text = dept_3.Text;
            rp.xrLabel_a.Text    = position_3.Text;
            rp.xr_pol_text.Text  = text_1.Text;
         
            rp.total_cost.Text   = tt_kcost3.Text;
            rp.card_name.Text    = comboBox4.Text;
            rp.card_num.Text     = cardnum2.Text;
            rp.r_name.Text       = name_3.Text;
            rp.day.Text          = currentDate;

            rp.ShowPreview();

        }

        private void make_rest_Print_PDF7(string print)
        {
            string currentDate   = DateTime.Now.ToString("yyyy년MM월dd일");
            FormanRtReport7 rp   = new FormanRtReport7();
            ReportPrintTool rt   = new ReportPrintTool(rp);
            rp.xrLabel_name.Text = name_4.Text;
            rp.xrLabel_dept.Text = dept_4.Text;
            rp.xrLabel_a.Text    = position_4.Text;
            rp.date1.Text        = date1.Text;
            rp.date2.Text        = date2.Text;
            rp.date3.Text        = date3.Text;
            rp.date4.Text        = date4.Text;
            rp.date5.Text        = date5.Text;
            rp.date6.Text        = date6.Text;
            rp.date7.Text        = date7.Text;
            rp.date8.Text        = date8.Text;
            rp.date9.Text        = date9.Text;
            rp.date10.Text       = date10.Text;
            rp.use1.Text         = use1.Text;
            rp.use2.Text         = use2.Text;
            rp.use3.Text         = use3.Text;
            rp.use4.Text         = use4.Text;
            rp.use5.Text         = use5.Text;
            rp.use6.Text         = use6.Text;
            rp.use7.Text         = use7.Text;
            rp.use8.Text         = use8.Text;
            rp.use9.Text         = use9.Text;
            rp.use10.Text        = use10.Text;
            rp.cost1.Text        = cost1.Text;
            rp.cost2.Text        = cost2.Text;
            rp.cost3.Text        = cost3.Text;
            rp.cost4.Text        = cost4.Text;
            rp.cost5.Text        = cost5.Text;
            rp.cost6.Text        = cost6.Text;
            rp.cost7.Text        = cost7.Text;
            rp.cost8.Text        = cost8.Text;
            rp.cost9.Text        = cost9.Text;
            rp.cost10.Text       = cost10.Text;
            rp.text1.Text        = text1.Text;
            rp.text2.Text        = text2.Text;
            rp.text3.Text        = text3.Text;
            rp.text4.Text        = text4.Text;
            rp.text5.Text        = text5.Text;
            rp.text6.Text        = text6.Text;
            rp.text7.Text        = text7.Text;
            rp.text8.Text        = text8.Text;
            rp.text9.Text        = text9.Text;
            rp.text10.Text       = text10.Text;
            rp.total_cost.Text   = tt_kcost4.Text;
            rp.bank_num.Text     = cardnum3.Text + " (예금주 : " + name.Text + " )";
            rp.bank_name.Text    = comboBox5.Text;
            rp.day.Text          = currentDate;
            rp.r_name.Text       = name_4.Text;
            rp.ShowPreview();
        }

        private void make_rest_Print_PDF8(string print)
        {
            string currentDate      = DateTime.Now.ToString("yyyy년MM월dd일");
            string StartDate        = dateEdit3.DateTime.ToString("yyyy-MM-dd");
            string EndDate          = dateEdit4.DateTime.ToString("yyyy-MM-dd");
            FormanRtReport_Draft rp = new FormanRtReport_Draft();
            ReportPrintTool rt      = new ReportPrintTool(rp);
            rp.xrLabel_name.Text   = name_5.Text;
            rp.xrLabel_dept.Text   = dept_5.Text;
            rp.xrLabel_a.Text      = position_5.Text;
            rp.xrLabel_Title.Text  = Draft_Title.Text;
            rp.xrLabel_buy.Text    = buy_Place.Text;
            rp.xrLabel_tt_pay.Text = Draft_pay.Text;
            rp.xr_pol_text.Text    = text_5.Text;       
            rp.day.Text            = currentDate;
            rp.r_name.Text         = name_5.Text;

            rp.ShowPreview();



        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            tt_exchange.Text = "";
            tt_kcost1.Text   = "";
            pay.Text         = "";
            totalSum         = 0.0;
            if (_tbl_Report != null && code1 == null)
            {
                _tbl_Report.Rows.Clear();  //  컬럼은 유지한 채 데이터만 삭제
                gridControl1.Refresh();
            }

            if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "국내")
            {

                tt_kcost1.Visible   = true;
                comboBox3.Visible   = true;
                cardnum1.Visible    = true;
                tt_exchange.Visible = false;
                label41.Visible     = true;
                label42.Visible     = true;
                label43.Visible     = false;
                //bill1.Visible     = false;

                bill10.Visible      = false;
                textBox73.Visible   = false;

                //label44.Visible   = false;
                label39.Visible     = false;
                label40.Visible     = false;
                label45.Visible     = false;
                label46.Visible     = false;
                bill11.Visible      = false;
                bill12.Visible      = false;
                bill13.Visible      = false;
                pay.Visible         = false;
                exchange.Visible    = false;
                tt_kcost2.Visible   = false;
                comboBox2.Visible   = false;
                location_2.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
                comboBox2.SelectedItem = "대한민국";
            }
            else if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "해외신용카드")
            {
                tt_kcost1.Visible   = true;
                comboBox3.Visible   = true;
                cardnum1.Visible    = true;
                tt_exchange.Visible = true;
                label41.Visible     = true;
                label42.Visible     = true;
                label43.Visible     = true;
                bill1.Visible       = true;
                bill10.Visible      = true;
                textBox73.Visible   = true;

                label44.Visible     = true;
                label39.Visible     = false;
                label40.Visible     = false;
                label45.Visible     = false;
                label46.Visible     = false;
                bill11.Visible      = false;
                bill12.Visible      = false;
                bill13.Visible      = false;
                pay.Visible         = false;
                exchange.Visible    = false;
                tt_kcost2.Visible   = false;
                comboBox2.Visible   = true;
                tt_kcost1.Text      = "";
                tt_kcost1.Enabled   = true;
                location_2.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            }
            else if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "해외현금")
            {
                tt_kcost1.Visible   = false;
                comboBox3.Visible   = false;
                cardnum1.Visible    = false;
                tt_exchange.Visible = false;
                label41.Visible     = false;
                label42.Visible     = false;
                label43.Visible     = false;                              
                bill1.Visible       = true;
                bill10.Visible      = false;
                textBox73.Visible   = false;
                label44.Visible     = true;
                label39.Visible     = true;
                label40.Visible     = true;
                label45.Visible     = true;
                label46.Visible     = true;
                bill11.Visible      = true;
                bill12.Visible      = true;
                bill13.Visible      = true;
                pay.Visible         = true;
                exchange.Visible    = true;
                tt_kcost2.Visible   = true;
                comboBox2.Visible   = true;
                location_2.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
                tt_kcost1.Enabled    = true;
            }
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem != null && comboBox2.SelectedItem.ToString() == "대한민국")
            {
                bill1.Text  = "KRW";                              
                bill10.Text = "KRW";
                bill11.Text = "KRW";
                bill12.Text = "KRW";

            }
            if (comboBox2.SelectedItem != null && comboBox2.SelectedItem.ToString() == "미국")
            {
                bill1.Text  = "USD";
                bill10.Text = "USD";
                bill11.Text = "USD";
                bill12.Text = "USD";

            }
            else if (comboBox2.SelectedItem != null && comboBox2.SelectedItem.ToString() == "베트남")
            {
                bill1.Text  = "VND";
                bill10.Text = "VND";
                bill11.Text = "VND";
                bill12.Text = "VND";

            }
            else if (comboBox2.SelectedItem != null && comboBox2.SelectedItem.ToString() == "중국")
            {
                bill1.Text  = "CNY";
                bill10.Text = "CNY";
                bill11.Text = "CNY";
                bill12.Text = "CNY";

            }
            else if (comboBox2.SelectedItem != null && comboBox2.SelectedItem.ToString() == "대만")
            {
                bill1.Text  = "TWD";
                bill10.Text = "TWD";
                bill11.Text = "TWD";
                bill12.Text = "TWD";

            }
        }

        private void Report_Refresh_button_Click(object sender, EventArgs e)
        {
            // 현재 선택된 TabPage 가져오기

            int currentTabIndex = tabReport.SelectedIndex;
            TabPage currentTab = tabReport.TabPages[currentTabIndex];
            string tName = currentTab.Name;
            int tNamenum = 0;
            if (tName == "tabBefore")
            {
                tNamenum = 0;
            }
            else if (tName =="tabAfter")
            {
                tNamenum = 1;
            }
            else if (tName =="tabAdjust")
            {
                tNamenum = 2;
            }
            else if (tName =="tabPay")
            {
                tNamenum = 3;
            }
            else if (tName =="tabServer")
            {
                tNamenum = 4;
            }
            else if (tName =="tabDraft")
            {
                tNamenum = 5;
            }
            if (currentTabIndex != null) // 탭이 선택되어 있는 경우만 실행
            {
                if (tNamenum == 0 && code1.Text != "")
                {                    
                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else if (tNamenum == 1 && code6.Text != "")
                {

                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else if (tNamenum == 2 && code2.Text != "")
                {
          
                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else if (tNamenum == 3 && code3.Text != "")
                {
     
                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else if (tNamenum == 4 && code4.Text != "")
                {
          
                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else if (tNamenum == 5 && code5.Text != "")
                {
                    
                    lst_M_Date_SelectedIndexChanged(null, null);
                }
                else
                {
                    foreach (Control ctrl in currentTab.Controls)
                    {
                        if (ctrl is TextBox)
                        {
                            ((TextBox)ctrl).Text = ""; // TextBox 초기화
                            if (currentTabIndex == 0)
                            {
                                text_2.Text     = "";
                                name_1.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_1.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_1.Text = Common.comVarUserPosition.ToString().Trim();
                                code1.Text      = "";
                            }
                            if (currentTabIndex == 1)
                            {
                                text_3.Text     = "";
                                name_6.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_6.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_6.Text = Common.comVarUserPosition.ToString().Trim();
                                code6.Text      = "";
                            }
                            else if (currentTabIndex == 2)
                            {
                                name_2.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_2.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_2.Text = Common.comVarUserPosition.ToString().Trim();
                                code2.Text      = "";
                            }
                            else if (currentTabIndex == 3)
                            {
                                text_1.Text     = "";
                                name_3.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_3.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_3.Text = Common.comVarUserPosition.ToString().Trim();
                                code3.Text      = "";
                            }
                            else if (currentTabIndex == 4)
                            {
                                name_4.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_4.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_4.Text = Common.comVarUserPosition.ToString().Trim();
                                code4.Text      = "";
                            }
                            else if (currentTabIndex == 5)
                            {
                                name_5.Text     = Common.comVarUser_K_Name.ToString().Trim();
                                dept_5.Text     = Common.comVarUserDEPT.ToString().Trim();
                                position_5.Text = Common.comVarUserPosition.ToString().Trim();
                                code5.Text      = "";
                                text_5.Text     = "";
                            }                 
                            textBox73.Text = "KRW";
                            bill13.Text    = "KRW";
                            textBox19.Text = "KRW";
                            }


                        else if (ctrl is System.Windows.Forms.ComboBox)
                        {
                            ((System.Windows.Forms.ComboBox)ctrl).SelectedIndex = 0; // ComboBox 선택 해제
                        }
                        else if (ctrl is DateEdit)
                        {
                            ((DateEdit)ctrl).EditValue = DateTime.Today; // DateEdit 초기화
                        }

                    }






                }


                // 특정 TextBox에 사용자 정보 다시 채우기

            }
        }




        private void textBox145_TextChanged(object sender, EventArgs e)
        {
            int cursorPosition  = cardnum3.SelectionStart;
            string filteredText = new string(cardnum3.Text.Where(c => char.IsDigit(c) || c == '-').ToArray());

            StringBuilder cleanedText = new StringBuilder();
            bool lastCharWasHyphen = false;

            foreach (char c in filteredText)
            {
                if (c == '-')
                {
                    if (!lastCharWasHyphen) 
                    {
                        cleanedText.Append(c);
                        lastCharWasHyphen = true;
                    }
                }
                else
                {
                    cleanedText.Append(c);
                    lastCharWasHyphen = false;
                }
            }

 
            string finalText = cleanedText.ToString();

            cardnum3.TextChanged -= textBox145_TextChanged;
            cardnum3.Text = finalText;

            cursorPosition = Math.Min(cursorPosition, finalText.Length);
            cardnum3.SelectionStart = cursorPosition;

            cardnum3.TextChanged += textBox145_TextChanged;
        }



        private void tabControl1_Selecting(object sender, TabControlCancelEventArgs e)
        {
            if (e.TabPage == tabServer && Common.comVarUserDEPT != "전산팀") // 특정 조건
            {
                e.Cancel = true; // 탭 선택 취소 (비활성화)
                MessageBox.Show("접근 권한이 없습니다. 전산팀만 이용 가능합니다.");
            }
        }



        private void Report_Save_button_Click(object sender, EventArgs e)
        {
            string currentTime = DateTime.Now.ToString("yyMMddHHmmss");
            string writeTime   = DateTime.Now.ToString("yyyy-MM-dd");

            // 현재 선택된 탭 페이지 가져오기
            TabPage currentTab = tabReport.SelectedTab;
            int sType          = tabReport.SelectedIndex;
            string sNameSTR = "";
            string sName = tabReport.TabPages[tabReport.SelectedIndex].Name.ToString().Trim().Replace("'","");
            if(sName=="tabBefore"){
                sNameSTR = "0";
            }
            else if (sName == "tabAfter")
            {
                sNameSTR = "1";
            }
            else if (sName == "tabAdjust")
            {
                sNameSTR = "2";
            }
            else if (sName == "tabPay")
            {
                sNameSTR = "3";
            }
            else if (sName == "tabServer")
            {
                sNameSTR = "4";
            }
            else if (sName == "tabDraft")
            {
                sNameSTR = "5";
            }

            // 랜덤 문자열 생성
            int length = 4;
            const string chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
            Random random = new Random();
            char[] result = new char[length];
            for (int i = 0; i < length; i++)
            {
                result[i] = chars[random.Next(chars.Length)];
            }
            string randomnum = string.Join("", result);
            string[] textBoxNames = { "use1", "date1", "cost1", "text1", 
                                 "use2","date2","cost2","text2",
                                 "use3","date3","cost3","text3",
                                 "use4","date4","cost4","text4",
                                 "use5","date5","cost5","text5",
                                 "use6","date6","cost6","text6",
                                 "use7","date7","cost7","text7",
                                 "use8","date8","cost8","text8",
                                 "use9","date9","cost9","text9",
                                 "use10","date10","cost10","text10"};

            // GridControl에서 데이터 추출 (textBoxNames2 대체)
            string gridData = "";
            if (sName == "tabAdjust") // sType가 1인 경우 (GridControl 사용)
            {
                GridView view = gridControl1.MainView as GridView;
                if (view != null)
                {
                    DataTable dt = gridControl1.DataSource as DataTable;
                    if (dt != null)
                    {
                        List<string> rowValues = new List<string>();
                        foreach (DataRow row in dt.Rows)
                        {
                            // 각 행의 데이터를 문자열로 변환
                            string rowData = string.Join("&#", row.ItemArray); // 각 셀 값을 &#로 구분
                            rowValues.Add(rowData);
                        }
                        gridData = string.Join("&%$#", rowValues); // 각 행을 &%$#로 구분
                    }
                }
            }

            // textBoxNames, textBoxNames1은 기존 로직 유지
            List<string> values = new List<string>();
            int count   = 0;
            string Note = "";

            if (sName == "tabServer")
            {
                foreach (string textBoxName in textBoxNames)
                {
                    foreach (Control ctrl in currentTab.Controls)
                    {
                        if (ctrl is TextBox && ctrl.Name == textBoxName)
                        {
                            values.Add(((TextBox)ctrl).Text);
                            count++;
                            if (count % 4 == 0)
                            {
                                values.Add("&%$#");
                            }
                            else
                            {
                                values.Add("&#");
                            }
                            break;
                        }
                    }
                }
                Note = string.Join("", values);

                string reportcode = currentTime + "_" + randomnum;
                string bank       = cardnum3.Text.ToString() + "&#" + name.Text + "&#" + comboBox5.Text;
                string stotal     = tt_kcost4.Text.Trim();
                string sResult    = "";
                
                if (code4.Text != "")
                {
                    sResult = f_co_report.ReportUpdate(code4.Text, sNameSTR, Common.comVarUserID, name_4.Text.ToString(), dept_4.Text.ToString(), position_4.Text.ToString()
                        , bank, Note
                        .Replace("'", "''"), writeTime, title4.Text, currentTime, "");
                    MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (code4.Text == "")
                {
                    if (title4.Text == "")
                    {
                        MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    else
                    {
                        sResult = f_co_report.ReportSave(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_4.Text.ToString(), dept_4.Text.ToString(), position_4.Text.ToString()
                            , bank, Note.Replace("'", "''"), writeTime, title4.Text, currentTime,stotal);
                        MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }

            if (sName == "tabPay")
            {

                Note              = text_1.Text;
                string reportcode = currentTime + "_" + randomnum;
                string bank       = cardnum2.Text.ToString() + "&#" + comboBox4.Text;
                string sResult    = "";
                string stotal     = tt_kcost3.Text.Trim();
                if (code3.Text != "")
                {
                    sResult = f_co_report.ReportUpdate(code3.Text, sNameSTR.ToString(), Common.comVarUserID, name_3.Text.ToString(), dept_3.Text.ToString(), position_3.Text.ToString()
                        , bank, Note.Replace("'", "''"), writeTime, title3.Text, currentTime, stotal);
                    MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (code3.Text == "")
                {
                    if (title3.Text == "")
                    {
                        MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    else
                    {
                        sResult = f_co_report.ReportSave(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_3.Text.ToString(), dept_3.Text.ToString(), position_3.Text.ToString()
                            ,bank, Note.Replace("'", "''"), writeTime, title3.Text, currentTime,stotal);
                        MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }

            if (sName == "tabAdjust")
            {
                // GridControl 데이터 사용
                Note              = gridData;
                string strip      = comboBox1.SelectedIndex.ToString();
                string reportcode = currentTime + "_" + randomnum;
                string bank       = cardnum1.Text.ToString() + "&#" + comboBox3.Text;
                string stotal     = "";

                string sResult = "";
                if (strip == "2")
                {
                    string location = location_2.Text + "&#" + comboBox2.Text;
                    stotal = tt_kcost1.Text;
                    if (code2.Text != "")
                    {
                        sResult = f_co_report.ReportUpdate_1(code2.Text, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                            , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                        MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else if (code2.Text == "")
                    {
                        if (title2.Text == "")
                        {
                            MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        else
                        {
                            sResult = f_co_report.ReportSave_1(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                                , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                            MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                }
                else if (strip == "1")
                {
                    string location = location_2.Text + "&#" + comboBox2.Text;
                    stotal          = tt_kcost2.Text;
                    if (code2.Text != "")
                    {
                        sResult = f_co_report.ReportUpdate_1(code2.Text, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                            , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                        MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else if (code2.Text == "")
                    {
                        if (title2.Text == "")
                        {
                            MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        else
                        {
                            sResult = f_co_report.ReportSave_1(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                                , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                            MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                }
                else if (strip == "0")
                {
                    stotal = tt_kcost1.Text;
                    if (code2.Text != "")
                    {
                        sResult = f_co_report.ReportUpdate_1(code2.Text, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                            , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location_2.Text, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                        MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else if (code2.Text == "")
                    {
                        if (title2.Text == "")
                        {
                            MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        else
                        {
                            sResult = f_co_report.ReportSave_1(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_2.Text.ToString(), dept_2.Text.ToString(), position_2.Text.ToString()
                                , dateEdit8.DateTime.ToString("yyyy-MM-dd"), dateEdit7.DateTime.ToString("yyyy-MM-dd"), bank, Note.Replace("'", "''"), writeTime, strip, member_2.Text, location_2.Text, company_2.Text, exchange.Text, stotal, title2.Text, currentTime);
                            MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    }
                }
            }


            if (sName == "tabAfter")
            {
              
                string reportcode = currentTime + "_" + randomnum;
                string sResult    = "";
                if (code6.Text != "")
                {
                    sResult = f_co_report.ReportUpdate(code6.Text, sNameSTR.ToString(), Common.comVarUserID, name_6.Text.ToString(), dept_6.Text.ToString(), position_6.Text.ToString()
                        , dateEdit9.DateTime.ToString("yyyy-MM-dd"), dateEdit10.DateTime.ToString("yyyy-MM-dd"), text_3.Text.Replace("'", "''"), writeTime, member_3.Text, location_3.Text, company_3.Text, "null", title6.Text, currentTime);
                    MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (code6.Text == "")
                {
                    if (title6.Text == "")
                    {
                        MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    else
                    {
                        sResult = f_co_report.ReportSave(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_6.Text.ToString(), dept_6.Text.ToString(), position_6.Text.ToString()
                        , dateEdit9.DateTime.ToString("yyyy-MM-dd"), dateEdit10.DateTime.ToString("yyyy-MM-dd"), text_3.Text.Replace("'", "''"), writeTime, member_3.Text, location_3.Text, company_3.Text,"null" ,title6.Text, currentTime);
                        MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            if (sName == "tabBefore")
            {

                string reportcode = currentTime + "_" + randomnum;
                string sResult    = "";
                if (code1.Text != "")
                {
                    sResult = f_co_report.ReportUpdate(code1.Text, sNameSTR.ToString(), Common.comVarUserID, name_1.Text.ToString(), dept_1.Text.ToString(), position_1.Text.ToString()
                        , dateEdit3.DateTime.ToString("yyyy-MM-dd"), dateEdit4.DateTime.ToString("yyyy-MM-dd"), text_2.Text.Replace("'", "''"), writeTime, member_1.Text, location_1.Text, company_1.Text, cost_1.Text, title1.Text, currentTime);
                    MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (code1.Text == "")
                {
                    if (title1.Text == "")
                    {
                        MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    else
                    {
                        sResult = f_co_report.ReportSave(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_1.Text.ToString(), dept_1.Text.ToString(), position_1.Text.ToString()
                            , dateEdit3.DateTime.ToString("yyyy-MM-dd"), dateEdit4.DateTime.ToString("yyyy-MM-dd"), text_2.Text.Replace("'", "''"), writeTime, member_1.Text, location_1.Text, company_1.Text, cost_1.Text, title1.Text, currentTime);
                        MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            if (sName == "tabDraft")
            {
 
                string reportcode = currentTime + "_" + randomnum;
                string sResult    = "";
                if (code5.Text != "")
                {
                    sResult = f_co_report.ReportUpdate(code5.Text, sNameSTR.ToString(), Common.comVarUserID, name_5.Text.ToString(), dept_5.Text.ToString(), position_5.Text.ToString()
                        , text_5.Text.ToString().Replace("'", "''"), writeTime, Draft_pay.Text.ToString(), buy_Place.Text.ToString(), Draft_Title.Text.ToString(), title5.Text.ToString(), currentTime);
                    MessageBox.Show("업데이트 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (code5.Text == "")
                {
                    if (title5.Text == "")
                    {
                        MessageBox.Show("제목을 입력해주세요", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    else
                    {
                        sResult = f_co_report.ReportSave(reportcode, sNameSTR.ToString(), Common.comVarUserID, name_5.Text.ToString(), dept_5.Text.ToString(), position_5.Text.ToString()
                        , text_5.Text.ToString().Replace("'", "''"), writeTime, Draft_pay.Text.ToString(), buy_Place.Text.ToString(), Draft_Title.Text.ToString(), title5.Text.ToString(), currentTime);
                        MessageBox.Show("저장 완료!", "메시지", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }

            // UI 갱신
            lst_M_Date.Items.Clear();
            lst_M_Date.Refresh();
            lst_M_Date_click(null, null);
        }


        private void Report_Delete_Button_Click(object sender, EventArgs e)
        {

            DialogResult result = MessageBox.Show("삭제하시겠습니까?", "삭제 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Question);


            if (result == DialogResult.Yes)
            {
                string sResult = "";

                int Tab = tabReport.SelectedIndex;
                string sNameSTR = "";
                string sName = tabReport.TabPages[tabReport.SelectedIndex].Name.ToString().Trim().Replace("'", "");
                if (sName == "tabBefore")
                {
                    sNameSTR = "0";
                }
                else if (sName == "tabAfter")
                {
                    sNameSTR = "1";
                }
                else if (sName == "tabAdjust")
                {
                    sNameSTR = "2";
                }
                else if (sName == "tabPay")
                {
                    sNameSTR = "3";
                }
                else if (sName == "tabServer")
                {
                    sNameSTR = "4";
                }
                else if (sName == "tabDraft")
                {
                    sNameSTR = "5";
                }
                if (sNameSTR == "0")
                {
                    sResult = f_co_report.ReportDelete(code1.Text);
                }
                else if (sNameSTR == "1")
                {
                    sResult = f_co_report.ReportDelete(code6.Text);
                }
                else if (sNameSTR == "2")
                {
                    sResult = f_co_report.ReportDelete(code2.Text);
                }
                else if (sNameSTR == "3")
                {
                    sResult = f_co_report.ReportDelete(code3.Text);
                }
                else if (sNameSTR == "4")
                {
                    sResult = f_co_report.ReportDelete(code4.Text);
                }
                else if (sNameSTR == "5")
                {
                    sResult = f_co_report.ReportDelete(code5.Text);
                }

                // 삭제 결과에 따라 메시지 표시
                if (sResult == "DELETE")
                {
                    MessageBox.Show("삭제가 완료되었습니다.");
                }
                else
                {
                    MessageBox.Show("삭제에 실패했습니다.");
                }
                lst_M_Date.Items.Clear();
                lst_M_Date.Refresh();
                Report_new_button_Click(null, null);
                lst_M_Date_click(null, null);
            }
            else
            {

                MessageBox.Show("삭제가 취소되었습니다.");
            }
        }



        private void TextBox_byte(object sender, EventArgs e)
        {
            const int MaxByteLength = 32; // 최대 16바이트
            TextBox textBox         = sender as TextBox;

            if (textBox != null)
            {
                string inputText = textBox.Text;
                int byteCount    = 0;
                int charIndex    = 0;

                //  바이트 계산 (영어=1바이트, 한글=2바이트)
                for (charIndex = 0; charIndex < inputText.Length; charIndex++)
                {
                    char c = inputText[charIndex];
                    int charByteSize = (c >= 0x00 && c <= 0x7F) ? 1 : 2; // ASCII 문자(영어, 숫자, 특수문자) = 1바이트, 그 외(한글 등) = 2바이트

                    if (byteCount + charByteSize > MaxByteLength)
                    {
                        MessageBox.Show("입력 제한: 최대 한글은 8자 영문은 16자까지 가능합니다.", "경고", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        break;
                    }
                    byteCount += charByteSize;
                }

                // 초과된 부분 잘라내기
                if (charIndex < inputText.Length)
                {
                    textBox.TextChanged   -= TextBox_byte; //  무한 루프 방지
                    textBox.Text           = inputText.Substring(0, charIndex); //  초과된 부분 제거
                    textBox.SelectionStart = textBox.Text.Length; //  커서 끝으로 이동
                    textBox.TextChanged   += TextBox_byte;
                }
            }
        }


        private int previousTabIndex = 0;
        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            // 현재 선택된 탭의 인덱스 가져오기
            int currentTabIndex = tabReport.SelectedIndex;

            // 이전 탭의 TextBox 초기화
            if (previousTabIndex != currentTabIndex)
            {
                TabPage previousTab = tabReport.TabPages[previousTabIndex];

            }

            // 현재 선택된 탭을 새로운 "이전 탭"으로 설정
            previousTabIndex = currentTabIndex;
            lst_M_Date.Items.Clear();
            isInitialLoad = true;
            lst_M_Date_click(null, null);
        }




        private void Report_new_button_Click(object sender, EventArgs e)
        {
            if (_tbl_Report != null)
            {
                _tbl_Report.Rows.Clear();  //  컬럼은 유지한 채 데이터만 삭제
                gridControl1.Refresh();
            }
            int currentTabIndex = tabReport.SelectedIndex;
            TabPage currentTab  = tabReport.TabPages[currentTabIndex];
            string sNameSTR = "";
            string sName = tabReport.TabPages[tabReport.SelectedIndex].Name.ToString().Trim().Replace("'", "");
            if (sName == "tabBefore")
            {
                sNameSTR = "0";
            }
            else if (sName == "tabAfter")
            {
                sNameSTR = "1";
            }
            else if (sName == "tabAdjust")
            {
                sNameSTR = "2";
            }
            else if (sName == "tabPay")
            {
                sNameSTR = "3";
            }
            else if (sName == "tabServer")
            {
                sNameSTR = "4";
            }
            else if (sName == "tabDraft")
            {
                sNameSTR = "5";
            }
            foreach (Control ctrl in currentTab.Controls)
            {
                if (ctrl is TextBox)
                {
                    ((TextBox)ctrl).Text = "";
                    if (sNameSTR == "0")
                    {
                        text_2.Text     = "";
                        name_1.Text     = Common.comVarUser_K_Name.ToString().Trim();
                        dept_1.Text     = Common.comVarUserDEPT.ToString().Trim();
                        position_1.Text = Common.comVarUserPosition.ToString().Trim();
                        code1.Text      = "";
                    }
                    else if (sNameSTR == "1")
                    {
                        text_3.Text     = "";
                        name_6.Text     = Common.comVarUser_K_Name.ToString().Trim();
                        dept_6.Text     = Common.comVarUserDEPT.ToString().Trim();
                        position_6.Text = Common.comVarUserPosition.ToString().Trim();
                        code6.Text      = "";

                    }
                    else if (sNameSTR == "2")
                    {
                        name_2.Text             = Common.comVarUser_K_Name.ToString().Trim();
                        dept_2.Text             = Common.comVarUserDEPT.ToString().Trim();
                        position_2.Text         = Common.comVarUserPosition.ToString().Trim();
                        code2.Text              = "";
                        comboBox1.SelectedIndex = 0;
                    }
                    else if (sNameSTR == "3")
                    {
                        text_1.Text     = "";
                        name_3.Text     = Common.comVarUser_K_Name.ToString().Trim();
                        dept_3.Text     = Common.comVarUserDEPT.ToString().Trim();
                        position_3.Text = Common.comVarUserPosition.ToString().Trim();
                        code3.Text      = "";
                    }
                    else if (sNameSTR == "4")
                    {
                        name_4.Text     = Common.comVarUser_K_Name.ToString().Trim();
                        dept_4.Text     = Common.comVarUserDEPT.ToString().Trim();
                        position_4.Text = Common.comVarUserPosition.ToString().Trim();
                        code4.Text      = "";
                    }
                    else if (sNameSTR == "5")
                    {
                        text_5.Text     = "";
                        name_5.Text     = Common.comVarUser_K_Name.ToString().Trim();
                        dept_5.Text     = Common.comVarUserDEPT.ToString().Trim();
                        position_5.Text = Common.comVarUserPosition.ToString().Trim();
                        code5.Text      = "";
                    }

                    textBox73.Text = "KRW";
                    bill13.Text    = "KRW";
                    textBox19.Text = "KRW";

                }
                else if (ctrl is DateEdit)
                {
                    ((DateEdit)ctrl).EditValue = DateTime.Today;  // DateEdit 초기화
                }
                else if (ctrl is System.Windows.Forms.ComboBox)
                {
                    ((System.Windows.Forms.ComboBox)ctrl).SelectedIndex = 0; // DateEdit 초기화
                }
            }
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private double totalSum = 0;
        private void Grid_Add_Btn_Click(object sender, EventArgs e)
        { 
            if(f_cost1.Text ==""|| f_date1.Text =="" || f_use1.Text == ""){
                MessageBox.Show("모든 값을 입력해주세요!", "입력 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                for (int i = gridView5.RowCount - 1; i >= 0; i--) 
                {
                    bool isEmpty = true;

                    foreach (DevExpress.XtraGrid.Columns.GridColumn column in gridView5.Columns)
                    {
                        object value = gridView5.GetRowCellValue(i, column);
                        if (value != null && !string.IsNullOrWhiteSpace(value.ToString()))
                        {
                            isEmpty = false;
                            break; // 한 개라도 값이 있으면 삭제 안 함
                        }
                    }

                    if (isEmpty)
                    {
                        gridView5.DeleteRow(i); // 해당 행 삭제
                    }
                }

                simple_Click(null,null);
            }
        }

        private void simple_Click(object sender, EventArgs e)
        {
            double inputValue;

            //  DataTable 초기화 및 컬럼 체크
            if (_tbl_Report == null)
                _tbl_Report = new DataTable();

            if (!_tbl_Report.Columns.Contains("g_date1"))
                _tbl_Report.Columns.Add("g_date1", typeof(string));
            if (!_tbl_Report.Columns.Contains("g_use1"))
                _tbl_Report.Columns.Add("g_use1", typeof(string));
            if (!_tbl_Report.Columns.Contains("g_cost1"))
                _tbl_Report.Columns.Add("g_cost1", typeof(string));
            if (!_tbl_Report.Columns.Contains("g_bill1"))
                _tbl_Report.Columns.Add("g_bill1", typeof(string));

            //  DataSource 바인딩
            gridControl1.DataSource = _tbl_Report;

            //  새로운 행 추가
            DataRow newRow    = _tbl_Report.NewRow();
            newRow["g_date1"] = f_date1.Text;
            newRow["g_use1"]  = f_use1.Text;
            newRow["g_cost1"] = f_cost1.Text;
            newRow["g_bill1"] = bill1.Text;
            _tbl_Report.Rows.Add(newRow);

            //  합계 처리
            if (!string.IsNullOrWhiteSpace(f_cost1.Text))
            {
                foreach (DataRow row in _tbl_Report.Rows)
                {
                    if (row["g_cost1"] != null && !string.IsNullOrWhiteSpace(row["g_cost1"].ToString()))
                    {
                        double value;
                        if (double.TryParse(row["g_cost1"].ToString().Replace(",", ""), out value))
                        {
                            totalSum += value;
                        }
                    }
                }

                
            }
            else
            {
                MessageBox.Show("숫자를 입력해주세요!", "입력 오류", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

            //  UI 클리어
            f_date1.Text = "";
            f_use1.Text  = "";
            f_cost1.Text = "";

            //  합계 UI 반영
            if (tt_exchange != null) tt_exchange.Text = totalSum.ToString("N0");
            if (pay != null) pay.Text                 = totalSum.ToString("N0");

            if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "국내")
            {
                tt_kcost1.Text    = totalSum.ToString("N0");
                tt_kcost1.Enabled = false;
            }
            else if (comboBox1.SelectedItem.ToString() != "국내")
            {
                tt_kcost1.Text    = "";
                tt_kcost1.Enabled = true;
            }

            //  RefreshData
            gridView5.RefreshData();
            totalSum = 0.0;
        }

        private void Grid_Delete_Btn_Click(object sender, EventArgs e)
        {
            if (gridView5.SelectedRowsCount > 0)
            {
                // 삭제 확인 메시지
                DialogResult result = MessageBox.Show("정말로 선택한 행을 삭제하시겠습니까?", "삭제 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                if (result == DialogResult.Yes) // 사용자가 "Yes"를 클릭했을 때만 삭제
                {
                    // 현재 선택된 행의 인덱스 가져오기
                    int rowHandle = gridView5.FocusedRowHandle;

                    // DataTable에서 삭제
                    if (rowHandle >= 0)
                    {
                        MessageBox.Show("삭제되었습니다.", "확인", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        _tbl_Report.Rows.RemoveAt(gridView5.GetDataSourceRowIndex(rowHandle));

                        // UI 업데이트
                        gridView5.RefreshData();

                        //  합계 처리
                        foreach (DataRow row in _tbl_Report.Rows)
                        {
                            if (row["g_cost1"] != null && !string.IsNullOrWhiteSpace(row["g_cost1"].ToString()))
                            {
                                double value;
                                if (double.TryParse(row["g_cost1"].ToString().Replace(",", ""), out value))
                                {
                                    totalSum += value;
                                }
                            }
                        }

                     
                        //  합계 UI 반영
                        if (tt_exchange != null) tt_exchange.Text = totalSum.ToString("N0");
                        if (pay != null) pay.Text = totalSum.ToString("N0");

                        if (comboBox1.SelectedItem != null && comboBox1.SelectedItem.ToString() == "국내")
                        {
                            tt_kcost1.Text = totalSum.ToString("N0");
                            tt_kcost1.Enabled = false;
                        }
                        else
                        {
                            tt_kcost1.Text    = "";
                            tt_kcost1.Enabled = true;
                        }

                        totalSum = 0.0;


                    }
                }
                else
                {
                    MessageBox.Show("취소되었습니다.", "확인", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            else
            {
                MessageBox.Show("삭제할 행을 선택해주세요!", "경고", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void btn_del_Click(object sender, EventArgs e)
        {
            try
            {
                GridView view = grd_Off_Viewer as GridView;
                if (view == null || view.FocusedRowHandle < 0)
                    return;

                // 특정 컬럼의 값 가져오기 (컬럼명이 "ColumnName"인 경우)
                string sUserID = view.GetRowCellValue(view.FocusedRowHandle, "off_code").ToString().Trim();
                string sName   = view.GetRowCellValue(view.FocusedRowHandle, "off_name").ToString().Trim();

                 DialogResult result = MessageBox.Show(sName+" 퇴사 처리 하시겠습니까?", "퇴사 확인", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);

                 if (result == DialogResult.Yes) // 사용자가 "Yes"를 클릭했을 때만 삭제
                 {
                     string sResult = f_co_user.USER_OFF_USER_DEL(sUserID);

                     if (sResult == "OK")
                     {
                         MessageBox.Show("퇴사 처리 되었습니다.", "확인", MessageBoxButtons.OK, MessageBoxIcon.Information);
                         OffUnit("USER");
                     }
                 }
               
            }
            catch
            {

            }
           

            

           
          }

        private void btn_user_Click(object sender, EventArgs e)
        {
            OffUnit("USER");
        }

        private void btn_nouser_Click(object sender, EventArgs e)
        {
            OffUnit("NOUSER");
        }

        private void AIR_Grid_Click(object sender, EventArgs e)
        {

        }

        private void cbyear_SelectedIndexChanged(object sender, EventArgs e)
        {
            PmUnit("code");
            NomiUnit();
            AIRUnit();
            FreeUnit();
            IBUnit();
        }

        private void cbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            NomiUnit();
            AIRUnit();
            FreeUnit();
            IBUnit();
        }

    /*    private void btn_perExcel_Click(object sender, EventArgs e)
        {
             //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "test" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_performance.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }*/
        private void btn_perExcel_Click(object sender, EventArgs e)
        {
            SaveFileDialog dlg = new SaveFileDialog
            {
                Filter = "Excel Files|*.xls",
                FileName = "AllData_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xls"
            };

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // 1. Workbook 생성
                    NPOI.SS.UserModel.IWorkbook workbook = new NPOI.HSSF.UserModel.HSSFWorkbook();

                    // 2. 스타일 설정 (PaleBlue로 변경)
                    NPOI.SS.UserModel.ICellStyle headerStyle = workbook.CreateCellStyle();
                    headerStyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                    headerStyle.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
                    headerStyle.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                    headerStyle.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                    headerStyle.FillForegroundColor = IndexedColors.PaleBlue.Index;
                    headerStyle.FillPattern = NPOI.SS.UserModel.FillPattern.SolidForeground;
                    headerStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                    headerStyle.VerticalAlignment = NPOI.SS.UserModel.VerticalAlignment.Center;

                    NPOI.SS.UserModel.IFont headerFont = workbook.CreateFont();
                    headerFont.IsBold = true;
                    headerStyle.SetFont(headerFont);

                    NPOI.SS.UserModel.ICellStyle cellStyle = workbook.CreateCellStyle();
                    cellStyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                    cellStyle.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
                    cellStyle.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                    cellStyle.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;

                    NPOI.SS.UserModel.ICellStyle numberStyle = workbook.CreateCellStyle();
                    numberStyle.CloneStyleFrom(cellStyle);
                    numberStyle.DataFormat = workbook.CreateDataFormat().GetFormat("#,##0");


                    // 3. 시트1: 연간 실적
                    NPOI.SS.UserModel.ISheet sheet1 = workbook.CreateSheet("연간 실적");
                    GridView viewPer = grd_performance.MainView as GridView;
                    AddTeamHeader(sheet1, 0,0, cbyear.SelectedItem.ToString()+"년 실적", headerStyle, viewPer.Columns.Count);
                    WriteGridToSheet(viewPer, sheet1, 1, 0, headerStyle, cellStyle);

                    // 4. 시트2: 팀별 실적 (왼쪽/상단 여백 추가)
                    NPOI.SS.UserModel.ISheet sheet2 = workbook.CreateSheet("팀별 실적");

                    GridView viewFree = FREE_Grid.MainView as GridView;
                    GridView viewNomi = NOMI_Grid.MainView as GridView;
                    GridView viewAir = AIR_Grid.MainView as GridView;
                    GridView viewIb = IB_Grid.MainView as GridView;

                    int rowSpacing = 2;
                    int colSpacing = 2;
                    int startRow = 1; // 1행부터 시작 (0행 비움)
                    int startCol = 1;  // B열부터 시작 (A열 비움)
                    int currentRowOffset = startRow;
                    int currentColOffset = startCol;

                    // FREE 팀
                    AddTeamHeader(sheet2, currentRowOffset, currentColOffset, "FREE 팀", headerStyle, viewFree.Columns.Count);
                    int freeEndRow = WriteGridToSheet(viewFree, sheet2, currentRowOffset + 1, currentColOffset, headerStyle, cellStyle);

                    // NOMI 팀
                    currentColOffset = startCol + viewFree.Columns.Count + colSpacing;
                    AddTeamHeader(sheet2, currentRowOffset, currentColOffset, "NOMI 팀", headerStyle, viewNomi.Columns.Count);
                    WriteGridToSheet(viewNomi, sheet2, currentRowOffset + 1, currentColOffset, headerStyle, cellStyle);

                    // AIR 팀
                    currentRowOffset = freeEndRow + rowSpacing + 1;
                    currentColOffset = startCol;
                    AddTeamHeader(sheet2, currentRowOffset, currentColOffset, "AIR 팀", headerStyle, viewAir.Columns.Count);
                    int airEndRow = WriteGridToSheet(viewAir, sheet2, currentRowOffset + 1, currentColOffset, headerStyle, cellStyle);

                    // IB 팀
                    currentColOffset = startCol + viewAir.Columns.Count + colSpacing;
                    AddTeamHeader(sheet2, currentRowOffset, currentColOffset, "수입 팀", headerStyle, viewIb.Columns.Count);
                    WriteGridToSheet(viewIb, sheet2, currentRowOffset + 1, currentColOffset, headerStyle, cellStyle);
                    RemoveEmptyRows(sheet1);
                    // 5. 저장
                    using (FileStream fs = new FileStream(dlg.FileName, FileMode.Create, FileAccess.Write))
                    {
                        workbook.Write(fs);
                    }

                    MessageBox.Show("엑셀 저장 완료", "완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("오류 발생: " + ex.Message);
                }
            }
        }





        private void AddTeamHeader(
            NPOI.SS.UserModel.ISheet sheet,
            int rowIdx,
            int colIdx,
            string teamName,
            NPOI.SS.UserModel.ICellStyle baseHeaderStyle,
            int gridColumnCount)
        {
            // 1. 팀 이름 행 생성
            NPOI.SS.UserModel.IRow teamRow = sheet.GetRow(rowIdx) ?? sheet.CreateRow(rowIdx);
            NPOI.SS.UserModel.ICell teamCell = teamRow.CreateCell(colIdx);
            teamCell.SetCellValue(teamName);

            // 2. 헤더 스타일 복제 + 테두리 유지
            NPOI.SS.UserModel.ICellStyle teamHeaderStyle = sheet.Workbook.CreateCellStyle();
            teamHeaderStyle.CloneStyleFrom(baseHeaderStyle); // 기존 스타일 복사
            teamCell.CellStyle = teamHeaderStyle; // 테두리 포함 스타일 적용

            // 3. 동적 병합 (그리드 열 수에 맞춤)
            int mergeEndCol = colIdx + gridColumnCount - 1;
            sheet.AddMergedRegion(new NPOI.SS.Util.CellRangeAddress(
                rowIdx, rowIdx,
                colIdx, mergeEndCol
            ));

            // 4. 병합된 셀의 테두리 강제 적용
            for (int i = colIdx; i <= mergeEndCol; i++)
            {
                ICell cell = teamRow.GetCell(i) ?? teamRow.CreateCell(i);
                cell.CellStyle = teamHeaderStyle; // 모든 셀에 동일한 스타일 적용
            }
        }


        private int WriteGridToSheet(GridView gridView, ISheet sheet, int startRow, int startCol,
                                     ICellStyle headerStyle, ICellStyle baseCellStyle)
        {
            if (gridView == null) return startRow;

            // 스타일 준비
            ICellStyle centerAlignStyle = sheet.Workbook.CreateCellStyle();
            centerAlignStyle.CloneStyleFrom(baseCellStyle);
            centerAlignStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;

            ICellStyle rightAlignStyle = sheet.Workbook.CreateCellStyle();
            rightAlignStyle.CloneStyleFrom(baseCellStyle);
            rightAlignStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Right;

            ICellStyle numberStyle = sheet.Workbook.CreateCellStyle();
            numberStyle.CloneStyleFrom(baseCellStyle);
            numberStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Right;
            numberStyle.DataFormat = sheet.Workbook.CreateDataFormat().GetFormat("#,##0");

            ICellStyle footerStyle = sheet.Workbook.CreateCellStyle();
            footerStyle.CloneStyleFrom(baseCellStyle);
            footerStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            footerStyle.FillPattern = FillPattern.SolidForeground;
            IFont footerFont = sheet.Workbook.CreateFont();
            footerFont.IsBold = true;
            footerStyle.SetFont(footerFont);

            ICellStyle footerNumberStyle = sheet.Workbook.CreateCellStyle();
            footerNumberStyle.CloneStyleFrom(numberStyle);
            footerNumberStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            footerNumberStyle.FillPattern = FillPattern.SolidForeground;
            footerNumberStyle.SetFont(footerFont);

            // 1. 헤더 생성
            IRow headerRow = sheet.GetRow(startRow) ?? sheet.CreateRow(startRow);

            for (int col = 0; col < gridView.Columns.Count; col++)
            {
                ICell cell = headerRow.CreateCell(startCol + col);
                cell.SetCellValue(gridView.Columns[col].Caption);
                cell.CellStyle = headerStyle;
            }

            // 2. 데이터 생성
            int dataRowCount = 0;
            bool hasFooterRow = false;

            for (int rowHandle = 0; rowHandle < gridView.RowCount; rowHandle++)
            {
                if (gridView.IsGroupRow(rowHandle)) continue;

                int rowIndex = startRow + 1 + dataRowCount;
                IRow dataRow = sheet.GetRow(rowIndex) ?? sheet.CreateRow(rowIndex);

                bool isFooterRow = false;
                object firstVal = gridView.GetRowCellValue(rowHandle, gridView.Columns[0]);
                if (firstVal != null)
                {
                    string text = firstVal.ToString();
                    if (text.Contains("합계") || text.Contains("총계"))
                    {
                        isFooterRow = true;
                        hasFooterRow = true;
                    }
                }

                for (int col = 0; col < gridView.Columns.Count; col++)
                {
                    object rawValue = gridView.GetRowCellValue(rowHandle, gridView.Columns[col]);
                    ICell cell = dataRow.CreateCell(startCol + col);

                    string rawText = rawValue != null ? rawValue.ToString() : "";

                    double parsedNumber;
                    bool isNumeric = double.TryParse(rawText.Replace(",", ""), out parsedNumber);
                    if (isNumeric)
                    {
                        cell.SetCellValue(parsedNumber);
                        cell.CellStyle = isFooterRow ? footerNumberStyle : numberStyle;
                    }
                    else
                    {
                        cell.SetCellValue(rawText);

                        if (isFooterRow)
                            cell.CellStyle = footerStyle;
                        else if (sheet.SheetName == "연간 실적")
                            cell.CellStyle = (col >= 3) ? rightAlignStyle : centerAlignStyle;
                        else if (sheet.SheetName == "팀별 실적")
                            cell.CellStyle = (col == 2) ? rightAlignStyle : (col <= 1 ? centerAlignStyle : baseCellStyle);
                        else
                            cell.CellStyle = baseCellStyle;
                    }
                }

                dataRowCount++;
            }

            // 3. 푸터가 없을 경우 수동 작성
            if (!hasFooterRow && dataRowCount > 0)
            {
                GridColumn totalColumn = null;
                for (int i = 0; i < gridView.Columns.Count; i++)
                {
                    GridColumn col = gridView.Columns[i];
                    if (col.FieldName == "총 실적" || col.Caption == "총 실적")
                    {
                        totalColumn = col;
                        break;
                    }
                }

                if (totalColumn != null)
                {
                    double total = 0;
                    for (int rowHandle = 0; rowHandle < gridView.RowCount; rowHandle++)
                    {
                        if (!gridView.IsGroupRow(rowHandle))
                        {
                            object value = gridView.GetRowCellValue(rowHandle, totalColumn);
                            string str = (value != null) ? value.ToString().Replace(",", "") : "";
                            double num;
                            if (double.TryParse(str, out num))
                            {
                                total += num;
                            }
                        }
                    }

                    int footerRowIdx = startRow + 1 + dataRowCount;
                    IRow footerRow = sheet.GetRow(footerRowIdx) ?? sheet.CreateRow(footerRowIdx);

                    ICell labelCell = footerRow.CreateCell(startCol);
                    labelCell.SetCellValue("합계");
                    labelCell.CellStyle = footerStyle;

                    int totalColIndex = startCol + totalColumn.VisibleIndex;
                    ICell totalCell = footerRow.CreateCell(totalColIndex);
                    totalCell.SetCellValue(total);
                    totalCell.CellStyle = footerNumberStyle;

                    for (int col = 0; col < gridView.Columns.Count; col++)
                    {
                        if (col != totalColumn.VisibleIndex && col != 0)
                        {
                            ICell empty = footerRow.CreateCell(startCol + col);
                            empty.CellStyle = footerStyle;
                        }
                    }

                    dataRowCount++;
                }
            }

            // 4. 열 자동 너비 조정
            for (int col = 0; col < gridView.Columns.Count; col++)
            {
                sheet.AutoSizeColumn(startCol + col);
            }

            return startRow + dataRowCount + 2;
        }

        // 시트 생성 후 빈 행/열 정리 (필요 시)
        private void RemoveEmptyRows(ISheet sheet)
        {
            for (int i = sheet.LastRowNum; i >= 0; i--)
            {
                IRow row = sheet.GetRow(i);
                if (row == null || row.Cells.All(c => c == null || string.IsNullOrEmpty(c.ToString())))
                {
                    sheet.RemoveRow(row);
                    if (row != null) sheet.ShiftRows(i + 1, sheet.LastRowNum, -1);
                }
            }
        }

        private void grd_gonggi_Click(object sender, EventArgs e)
        {

        }

        private void AIR_Grid_Click_1(object sender, EventArgs e)
        {

        }

        private void gridcontrol_Click(object sender, EventArgs e)
        {

        }

        private void grd_msg_Click(object sender, EventArgs e)
        {

        }
        /*     private void exchage_TextChanged(object sender, EventArgs e)
{
double exchangeValue;
double payValue;
if (double.TryParse(exchange.Text.Replace(",", ""), out  exchangeValue))
{
// pay 텍스트 박스의 값을 파싱 (pay 텍스트 박스가 있다고 가정)
if (double.TryParse(pay.Text.Replace(",", ""), out  payValue))
{
// exchange - pay 계산
double result = exchangeValue - payValue;

// 계산 결과를 tt_kcost2 텍스트 박스에 넣음
tt_kcost2.Text = result.ToString("N0");
}
else
{


}
}
else
{


}
}*/


        /*    private void btn_ExportExcel_Click(object sender, EventArgs e)
            {
                SaveFileDialog dlg = new SaveFileDialog
                {
                    Filter = "Excel Files|*.xls",
                    FileName = "MergedGrid_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xls"
                };

                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        IWorkbook workbook = new HSSFWorkbook();
                        ISheet sheet = workbook.CreateSheet("팀별 실적");

                        // 스타일 정의
                        ICellStyle headerStyle = workbook.CreateCellStyle();
                        headerStyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                        headerStyle.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
                        headerStyle.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                        headerStyle.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                        headerStyle.FillForegroundColor = IndexedColors.PaleBlue.Index;
                        headerStyle.FillPattern = FillPattern.SolidForeground;

                        IFont headerFont = workbook.CreateFont();
                        headerFont.IsBold = true;
                        headerStyle.SetFont(headerFont);

                        ICellStyle cellStyle = workbook.CreateCellStyle();
                        cellStyle.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
                        cellStyle.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
                        cellStyle.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                        cellStyle.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;

                        // 각 GridView 가져오기
                        GridView viewFree = FREE_Grid.MainView as GridView;
                        GridView viewNomi = NOMI_Grid.MainView as GridView;
                        GridView viewAir = AIR_Grid.MainView as GridView;
                        GridView viewIb = IB_Grid.MainView as GridView;

                        // 위치 지정
                        int currentRowOffset = 0;
                        int currentColOffset = 0;

                        // FREE
                        currentRowOffset = WriteGridToSheet(viewFree, sheet, currentRowOffset, currentColOffset, headerStyle, cellStyle);

                        // NOMI
                        currentRowOffset = 0;
                        currentColOffset = viewFree.Columns.Count + 2;
                        WriteGridToSheet(viewNomi, sheet, currentRowOffset, currentColOffset, headerStyle, cellStyle);

                        // AIR
                        currentRowOffset = viewFree.RowCount + 2;
                        currentColOffset = 0;
                        WriteGridToSheet(viewAir, sheet, currentRowOffset, currentColOffset, headerStyle, cellStyle);

                        // IB
                        currentColOffset = viewFree.Columns.Count + 2;
                        WriteGridToSheet(viewIb, sheet, currentRowOffset, currentColOffset, headerStyle, cellStyle);

                        // 저장
                        using (FileStream fs = new FileStream(dlg.FileName, FileMode.Create, FileAccess.Write))
                        {
                            workbook.Write(fs);
                        }

                        MessageBox.Show("엑셀 저장 완료 (한 시트에 병합됨)", "완료", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("엑셀 저장 중 오류 발생: " + ex.Message);
                    }
                }
            }*/

    }
}
