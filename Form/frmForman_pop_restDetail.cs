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
using OMS.Report;
using OMS;
using DevExpress.XtraGrid;

using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraReports.UI;
using DevExpress.XtraSplashScreen;
using OMS.Properties;
using F_LOGIS_CODE.Form;

using System.Net.Mail;

using System.Diagnostics;
using OMS.Form;

using System;
using System.Collections.Generic;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

using System.Runtime.InteropServices;

using DevExpress.XtraEditors.Repository;
namespace OMS.Form
{

    public partial class frmForman_pop_restDetail : DevExpress.XtraEditors.XtraForm
    {
        DevExpress.XtraReports.UI.XtraReport xr = new DevExpress.XtraReports.UI.XtraReport();
        SqlDataReader dr_1, dr_2, dr_3;
        private string sUserID;
        private string sName;
        private string sALLcnt;
        private string sALLAddcnt;
        private string sUsedcnt;
        private string sunUsedcnt;
        private string sOFFcnt;
        private string startDate;
        private string endDate;
        private string sYear;
        private string sMonth;
        private string sOFFtime;
        private string sNotiCode;

        public class ListBoxItem
        {
            public string Text { get; set; } // 표시될 텍스트
            public string Value { get; set; } // 숨겨진 값

            public override string ToString()
            {
                return Text; // ListBox에 표시될 텍스트
            }
        }

        public frmForman_pop_restDetail(string sUserID, string sName, string sALLcnt, string sALLAddcnt, string sUsedcnt, string sunUsedcnt, string sYear)
        {
            InitializeComponent();
            this.sYear = sYear;
            this.sUserID = sUserID;
            this.sName = sName;
            this.sALLcnt = sALLcnt;
            this.sALLAddcnt = sALLAddcnt;
            this.sUsedcnt = sUsedcnt;
            this.sunUsedcnt = sunUsedcnt;
            this.sOFFcnt = sOFFcnt;
            this.startDate = startDate;
            this.endDate = endDate;
            this.sMonth = sMonth;
            this.sOFFtime = sOFFtime;
            string sOffSTR    = "";
            this.sNotiCode = sNotiCode;

            string sCnt_1  = "0";
            string sCnt_2  = "0";
            string sCnt_3  = "0";
            string sCnt_4  = "0";
            string sCnt_5  = "0";
            string sCnt_6  = "0";
            string sCnt_7  = "0";
            string sCnt_8  = "0";
            string sCnt_9  = "0";
            string sCnt_10 = "0";
            string sCnt_11 = "0";
            string sCnt_12 = "0";

            listBox_1.Items.Clear();
            listBox_2.Items.Clear();
            listBox_3.Items.Clear();
            listBox_4.Items.Clear();
            listBox_5.Items.Clear();
            listBox_6.Items.Clear();
            listBox_7.Items.Clear();
            listBox_8.Items.Clear();
            listBox_9.Items.Clear();
            listBox_10.Items.Clear();
            listBox_11.Items.Clear();
            listBox_12.Items.Clear();


            pop_rest_ID.Text       = "  "+sUserID;
            pop_rest_name.Text     = "  "+sName;
            pop_rest_allcnt.Text   = "  "+sALLcnt;
            pop_rest_addcnt.Text   = "  "+sALLAddcnt;
            pop_rest_usecnt.Text   = "  "+sUsedcnt;
            pop_rest_unusecnt.Text = "  "+sunUsedcnt;

            try
            {
                dr_1 = f_co_user.Get_Rest_CeoCheck(sYear + "-01-01", sYear + "12-31", sUserID.ToString().Trim());
                while (dr_1.Read())
                {
                    startDate = dr_1["sStartDate"].ToString().Trim().Replace(",", "");
                    endDate   = dr_1["sEndDate"].ToString().Trim().Replace(",", "");
                    sOFFcnt   = dr_1["sOffCnt"].ToString().Trim().Replace(",", "");
                    sOFFtime  = dr_1["sOffTime"].ToString().Trim().Replace(",", "");
                    sNotiCode = dr_1["sNotiCode"].ToString().Trim().Replace(",", "");

                    if (startDate == endDate)
                    {
                        if (sOFFcnt == "1")
                        {
                            sOffSTR = startDate + " [" +sOFFcnt+ "일]";
                        }
                        else if (sOFFcnt =="0.5")
                        {
                            sOffSTR = startDate + " [" + sOFFcnt + "일]" + sOFFtime ;
                        }
                        else if (sOFFcnt == "0.25")
                        {
                            sOffSTR = startDate + " [" + sOFFcnt + "일]" + "( "+sOFFtime+" )";
                        }

                    }
                    else
                    {
                        sOffSTR = startDate + "~" + endDate + " [" + sOFFcnt + "일]";
                    }
                    ListBoxItem item = new ListBoxItem
                    {
                        Text = sOffSTR, // 표시될 텍스트
                        Value = sNotiCode
                        // 숨겨진 값
                    };
                    DateTime parsedDate = DateTime.Parse(startDate);
                    sMonth = parsedDate.Month.ToString();

                    if (sMonth == "1")
                    {
                        listBox_1.Items.Add(item);
                        sCnt_1 = (double.Parse(sCnt_1) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_1 != "")
                        {
                            checkBox1.Checked = true;
                        }
                    }
                    else if (sMonth == "2")
                    {
                        listBox_2.Items.Add(item);
                        sCnt_2 = (double.Parse(sCnt_2) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_2 != "")
                        {
                            checkBox2.Checked = true;
                        }
                    }
                    else if (sMonth == "3")
                    {
                        listBox_3.Items.Add(item);
                        sCnt_3 = (double.Parse(sCnt_3) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_3 != "")
                        {
                            checkBox3.Checked = true;
                        }
                    }
                    else if (sMonth == "4")
                    {
                        listBox_4.Items.Add(item);
                        sCnt_4 = (double.Parse(sCnt_4) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_4 != "")
                        {
                            checkBox4.Checked = true;
                        }
                    }
                    else if (sMonth == "5")
                    {
                        listBox_5.Items.Add(item);
                        sCnt_5 = (double.Parse(sCnt_5) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_5 != "")
                        {
                            checkBox5.Checked = true;
                        }
                    }
                    else if (sMonth == "6")
                    {
                        listBox_6.Items.Add(item);
                        sCnt_6 = (double.Parse(sCnt_6) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_6 != "")
                        {
                            checkBox6.Checked = true;
                        }
                    }
                    else if (sMonth == "7")
                    {
                        listBox_7.Items.Add(item);
                        sCnt_7 = (double.Parse(sCnt_7) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_7 != "")
                        {
                            checkBox7.Checked = true;
                        }
                    }
                    else if (sMonth == "8")
                    {
                        listBox_8.Items.Add(item);
                        sCnt_8 = (double.Parse(sCnt_8) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_8 != "")
                        {
                            checkBox8.Checked = true;
                        }
                    }
                    else if (sMonth == "9")
                    {
                        listBox_9.Items.Add(item);
                        sCnt_9 = (double.Parse(sCnt_9) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_9 != "")
                        {
                            checkBox9.Checked = true;
                        }
                    }
                    else if (sMonth == "10")
                    {
                        listBox_10.Items.Add(item);
                        sCnt_10 = (double.Parse(sCnt_10) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_10 != "")
                        {
                            checkBox10.Checked = true;
                        }
                    }
                    else if (sMonth == "11")
                    {
                        listBox_11.Items.Add(item);
                        sCnt_11 = (double.Parse(sCnt_11) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_11 != "")
                        {
                            checkBox11.Checked = true;
                        }
                    }
                    else if (sMonth == "12")
                    {
                        listBox_12.Items.Add(item);
                        sCnt_12 = (double.Parse(sCnt_12) + double.Parse(sOFFcnt)).ToString();
                        if (sCnt_12 != "")
                        {
                            checkBox12.Checked = true;
                        }
                    }


                }

                txt_cnt_1.Text  =  sCnt_1 + "일";
                txt_cnt_2.Text  =  sCnt_2 + "일";
                txt_cnt_3.Text  =  sCnt_3 + "일";
                txt_cnt_4.Text  =  sCnt_4 + "일";
                txt_cnt_5.Text  =  sCnt_5 + "일";
                txt_cnt_6.Text  =  sCnt_6 + "일";
                txt_cnt_7.Text  =  sCnt_7 + "일";
                txt_cnt_8.Text  =  sCnt_8 + "일";
                txt_cnt_9.Text  =  sCnt_9 + "일";
                txt_cnt_10.Text =  sCnt_10+ "일";
                txt_cnt_11.Text =  sCnt_11+ "일";
                txt_cnt_12.Text =  sCnt_12+ "일";
            }
            catch
            {

            }
           
                
                
        }

        private void ListBox_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            ListBox[] listBoxes = { listBox_1, listBox_2, listBox_3, listBox_4, listBox_5, listBox_6, 
                        listBox_7, listBox_8, listBox_9, listBox_10, listBox_11, listBox_12 };
            ListBox listBox = sender as ListBox;
            if (listBox != null && listBox.SelectedIndex != -1) // 선택된 항목이 있는 경우만 실행
            {
                ListBoxItem selectedItem = (ListBoxItem)listBox.SelectedItem;
                sNotiCode = selectedItem.Value;

                xr.Pages.Clear();

                dr_3 = f_co_report.Get_Rest_CeoCheck(sNotiCode);
                if (dr_3.HasRows)
                {
                    while (dr_3.Read())
                    {
                        make_rest_Print_PDF(dr_3);
                    }
                }

                xr.ShowPreview();
            }
        }
        
       /* private void List_SelectedIndexChaged(object sender, EventArgs e)
        {
            xr.Pages.Clear();
           
            ListBox[] listBoxes = { listBox_1, listBox_2, listBox_3, listBox_4, listBox_5, listBox_6, 
                        listBox_7, listBox_8, listBox_9, listBox_10, listBox_11, listBox_12 };

            foreach (ListBox listBox in listBoxes)
            {
                if (listBox.SelectedItem != null)
                {
                    ListBoxItem selectedItem = (ListBoxItem)listBox.SelectedItem;
                    // 선택된 항목 처리
                    sNotiCode = selectedItem.Value;
                }
            }
             
            dr_3 = f_co_report.Get_Rest_CeoCheck(sNotiCode);
            if (dr_3.HasRows)
            {
                while (dr_3.Read())
                {
                    make_rest_Print_PDF(dr_3);
                    
                }
            }

            xr.ShowPreview();
        }*/

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            // CheckBox 배열과 월 배열 정의
            xr.Pages.Clear();
            CheckBox[] checkBoxes = { checkBox1, checkBox2, checkBox3, checkBox4, checkBox5, checkBox6,
                                      checkBox7, checkBox8, checkBox9, checkBox10, checkBox11, checkBox12 };
            string[] months = { "01", "02", "03", "04", "05", "06", 
                                "07", "08", "09", "10", "11", "12" };

            // 각 CheckBox 상태에 따라 데이터 처리
            for (int i = 0; i < checkBoxes.Length; i++)
            {
                if (checkBoxes[i].Checked)
                {
                    // 선택된 월로 쿼리 실행
                    string sMonth = months[i];
                    dr_3 = f_co_user.Get_Rest_CeoCheck(sYear + "-" + sMonth + "-01",
                                                       sYear + "-" + sMonth + "-31",
                                                       sUserID.ToString().Trim());

                    // 데이터가 없는 경우 처리
                    if (dr_3 == null || !dr_3.HasRows)
                    {
                        MessageBox.Show("데이터가 없습니다.");
                        continue; // 다음 CheckBox로 넘어감
                    }

                    // 데이터가 있는 경우 처리
                    while (dr_3.Read())
                    {
                        make_rest_Print_PDF(dr_3); // 데이터 처리
                    }
                }
            }


            xr.ShowPreview();

        }
        private void make_rest_Print_PDF(SqlDataReader dr_3)
        {


            DateTime StartDate = DateTime.Parse(dr_3["sStartDate"].ToString()); // dr_3에서 start_date를 가져옴
            DateTime EndDate = DateTime.Parse(dr_3["sEndDate"].ToString()); // dr_3에서 end_date를 가져옴

            // 두 날짜 차이를 계산
            TimeSpan dateDifference = EndDate - StartDate;
            int daysDifference = dateDifference.Days + 1;

            //=====


            FormanRestReport rp = new FormanRestReport();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            //=====

            if (StartDate == EndDate)
            {
                if (dr_3["sOFFcnt"].ToString().Trim() == "1")
                {
                    rp.xr_pol_name.Text = "1일";
                }
                else if (dr_3["sOFFcnt"].ToString().Trim() == "0.5")
                {
                    rp.xr_pol_name.Text = "0.5일  " + dr_3["sOffTime"].ToString().Trim();
                }
                else if (dr_3["sOFFcnt"].ToString().Trim() == "0.25")
                {
                    rp.xr_pol_name.Text = "0.25일   (" + dr_3["sOffTime"].ToString().Trim() + ")";
                }
                rp.xr_pol_date.Text = StartDate.ToShortDateString();
            }
            else
            {
                rp.xr_pol_date.Text = StartDate.ToShortDateString() + " - " + EndDate.ToShortDateString();
                rp.xr_pol_name.Text = daysDifference + "일";
            }

            dr_1 = f_om_notics.select_d_rest(dr_3["sWriter"].ToString().Trim());
            dr_2 = f_om_notics.select_p_rest(dr_3["sWriter"].ToString().Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    string dept_id = dr_1["dept_name"].ToString().Trim();

                    // 로직 처리
                    rp.xrLabel9.Text = dept_id;
                }
            }
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    string position_id = dr_2["position_name"].ToString().Trim();
                    // 로직 처리
                    rp.xrLabel10.Text = position_id;
                }
            }

            rp.xrLabel11.Text = pop_rest_name.Text;
            rp.CreateDocument();
            foreach (DevExpress.XtraPrinting.Page page in rp.Pages) { xr.Pages.Add(page); }


        }

        private void checkBox10_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void checkBox9_CheckedChanged(object sender, EventArgs e)
        {

        }
    


    }
}