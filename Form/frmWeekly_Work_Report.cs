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
using System.Data.SqlClient;

using F_LOGIS_CODE.CommonA;
using OMS.SQL;
using F_LOGIS_CODE.SQL;
using System.IO;

namespace OMS.Form
{
    public partial class frmWeekly_Work_Report : DevExpress.XtraEditors.XtraForm
    {
        //=====        
        string sDocument_Path = @"\\203.242.219.180\Document\";

        Point PanelMouseDownLocation;

        public frmWeekly_Work_Report()
        {
            InitializeComponent();
            formClear();
        }

        private void pop_Acc_Partner_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_Doc_Partner_Code_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_Partner_Code_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;
            string sDept_1_Name = "영업팀", sDept_2_Name = "해외영업팀", sDept_3_Name = "베트남 지사", sDept_4_Name = "관세팀", sDept_5_Name = "업무팀", sDept_6_Name = "전산팀";

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1;

            //=====
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");           

            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report(sReport_Date);
            if (!dr_1.HasRows)
            {
                //===== 저장
                DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {               
                    dr_1.Close();
                    return;
                }

                sResult = f_om_weekly_work_report.save_Weekly_Work_Report(sReport_Date, sDept_1_Name, mom_Report1.Text.Trim(), mom_Plan1.Text.Trim(), sDept_2_Name, mom_Report2.Text.Trim(), 
                                                                          mom_Plan2.Text.Trim(), sDept_3_Name, mom_Report3.Text.Trim(), mom_Plan3.Text.Trim(), sDept_4_Name, mom_Report4.Text.Trim(), 
                                                                          mom_Plan4.Text.Trim(), sDept_5_Name, mom_Report5.Text.Trim(), mom_Plan5.Text.Trim(), sDept_6_Name, mom_Report6.Text.Trim(),
                                                                          mom_Plan6.Text.Trim(), mom_Car.Text.Trim(), mom_liq.Text.Trim(), mom_FMOLS.Text.Trim());                
                Application.DoEvents();
                
                XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                //===== Update
                DialogResult sYesNo = XtraMessageBox.Show("수정 하시겠습니까...?\0\0\0\0\0", "[ 수정 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    dr_1.Close();
                    return;
                }

                sResult = f_om_weekly_work_report.update_Weekly_Work_Report(sReport_Date, sDept_1_Name, mom_Report1.Text.Trim(), mom_Plan1.Text.Trim(), sDept_2_Name, mom_Report2.Text.Trim(), 
                                                                            mom_Plan2.Text.Trim(), sDept_3_Name, mom_Report3.Text.Trim(), mom_Plan3.Text.Trim(), sDept_4_Name, mom_Report4.Text.Trim(), 
                                                                            mom_Plan4.Text.Trim(), sDept_5_Name, mom_Report5.Text.Trim(), mom_Plan5.Text.Trim(), sDept_6_Name, mom_Report6.Text.Trim(),
                                                                            mom_Plan6.Text.Trim(), mom_Car.Text.Trim(), mom_liq.Text.Trim(), mom_FMOLS.Text.Trim());                               
                Application.DoEvents();

                XtraMessageBox.Show("주간 업무 보고 자료가 수정 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            dr_1.Close();

            //=====
            formClear();
            dtm_Date1.Text = sReport_Date;
            cmd_Search_Click(null, null);
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1;

            //=====
            formClear(); Application.DoEvents();

            //=====
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");           

            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report(sReport_Date);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                
                mom_Report1.Text = dr_1["DEPT_1_REPORT"].ToString();
                mom_Plan1.Text = dr_1["DEPT_1_PLAN"].ToString();

                mom_Report2.Text = dr_1["DEPT_2_REPORT"].ToString();
                mom_Plan2.Text = dr_1["DEPT_2_PLAN"].ToString();

                mom_Report3.Text = dr_1["DEPT_3_REPORT"].ToString();
                mom_Plan3.Text = dr_1["DEPT_3_PLAN"].ToString();

                mom_Report4.Text = dr_1["DEPT_4_REPORT"].ToString();
                mom_Plan4.Text = dr_1["DEPT_4_PLAN"].ToString();

                mom_Report5.Text = dr_1["DEPT_5_REPORT"].ToString();
                mom_Plan5.Text = dr_1["DEPT_5_PLAN"].ToString();

                mom_Report6.Text = dr_1["DEPT_6_REPORT"].ToString();
                mom_Plan6.Text = dr_1["DEPT_6_PLAN"].ToString();

                mom_Car.Text = dr_1["CAR_SALES"].ToString();
                mom_liq.Text = dr_1["LIQ_SALES"].ToString();
                mom_FMOLS.Text = dr_1["FMOLS_SALES"].ToString();

                txt_dept_1_File1.Text = dr_1["dept_1_f_name1"].ToString().Trim();
                txt_dept_1_File2.Text = dr_1["dept_1_f_name2"].ToString().Trim();
                txt_dept_1_File3.Text = dr_1["dept_1_f_name3"].ToString().Trim();
                txt_dept_2_File1.Text = dr_1["dept_2_f_name1"].ToString().Trim();
                txt_dept_2_File2.Text = dr_1["dept_2_f_name2"].ToString().Trim();
                txt_dept_2_File3.Text = dr_1["dept_2_f_name3"].ToString().Trim();

                if (txt_dept_1_File1.Text != "")
                    cmd_View1_Sales.Enabled = true;
                else
                    cmd_View1_Sales.Enabled = false;

                //=====
                if (txt_dept_1_File2.Text != "")
                    cmd_View2_Sales.Enabled = true;
                else
                    cmd_View2_Sales.Enabled = false;

                if (txt_dept_1_File3.Text != "")
                    cmd_View3_Sales.Enabled = true;
                else
                    cmd_View3_Sales.Enabled = false;

                if (txt_dept_2_File1.Text != "")
                    cmd_View1_Oversea.Enabled = true;
                else
                    cmd_View1_Oversea.Enabled = false;

                if (txt_dept_2_File2.Text != "")
                    cmd_View2_Oversea.Enabled = true;
                else
                    cmd_View2_Oversea.Enabled = false;

                if (txt_dept_2_File3.Text != "")
                    cmd_View3_Oversea.Enabled = true;
                else
                    cmd_View3_Oversea.Enabled = false;

                //=====
                if (txt_dept_1_File1.Text != "")
                    cmd_View1_Sales_.Enabled = true;
                else
                    cmd_View1_Sales_.Enabled = false;

                if (txt_dept_1_File2.Text != "")
                    cmd_View2_Sales_.Enabled = true;
                else
                    cmd_View2_Sales_.Enabled = false;

                if (txt_dept_1_File3.Text != "")
                    cmd_View3_Sales_.Enabled = true;
                else
                    cmd_View3_Sales_.Enabled = false;

                if (txt_dept_2_File1.Text != "")
                    cmd_View1_Oversea_.Enabled = true;
                else
                    cmd_View1_Oversea_.Enabled = false;

                if (txt_dept_2_File2.Text != "")
                    cmd_View2_Oversea_.Enabled = true;
                else
                    cmd_View2_Oversea_.Enabled = false;

                if (txt_dept_2_File3.Text != "")
                    cmd_View3_Oversea_.Enabled = true;
                else
                    cmd_View3_Oversea_.Enabled = false;

                //=====
                if (txt_dept_1_File1.Text != "")
                    cmd_File1_Sales_DEL.Enabled = true;
                else
                    cmd_File1_Sales_DEL.Enabled = false;

                if (txt_dept_1_File2.Text != "")
                    cmd_File2_Sales_DEL.Enabled = true;
                else
                    cmd_File2_Sales_DEL.Enabled = false;

                if (txt_dept_1_File3.Text != "")
                    cmd_File3_Sales_DEL.Enabled = true;
                else
                    cmd_File3_Sales_DEL.Enabled = false;

                if (txt_dept_2_File1.Text != "")
                    cmd_File1_Oversea_DEL.Enabled = true;
                else
                    cmd_File1_Oversea_DEL.Enabled = false;

                if (txt_dept_2_File2.Text != "")
                    cmd_File2_Oversea_DEL.Enabled = true;
                else
                    cmd_File2_Oversea_DEL.Enabled = false;

                if (txt_dept_2_File3.Text != "")
                    cmd_File3_Oversea_DEL.Enabled = true;
                else
                    cmd_File3_Oversea_DEL.Enabled = false;

                lbl_W_Name.Text = f_co_user.Get_USER_K_Name(dr_1["W_ID"].ToString()).Trim();
            }
            else
            {
                formClear();
                XtraMessageBox.Show("해당일에는 주간 업무 보고자료가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }
            dr_1.Close();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sReport_Date;

            //=====
            if (Common.comVarUser_K_Name == "김승현" || Common.comVarUser_K_Name == "전승진" || Common.comVarUserDEPT == "전산팀")
            {

                //=====
                if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
                {
                    XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Date1.Focus();
                    return;
                }
                //=====
                SqlDataReader dr_1;

                //=====
                sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");
                dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report(sReport_Date);
                if (!dr_1.HasRows)
                {
                    dr_1.Close();
                    XtraMessageBox.Show("해당일에는 주간 업무 보고자료가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_Date1.Focus();
                    return;
                }
                dr_1.Close();

                //=====
                DialogResult sYesNo = XtraMessageBox.Show("삭제 하시겠습니까...?\0\0\0\0\0", "[ 삭제 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }

                //=====
                sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //===== 파일 삭제
                if (txt_dept_1_File1.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File1.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File1.Text); Application.DoEvents();
                    }
                }

                if (txt_dept_1_File2.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File2.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File2.Text); Application.DoEvents();
                    }
                }

                if (txt_dept_1_File3.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File3.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File3.Text); Application.DoEvents();
                    }
                }

                if (txt_dept_2_File1.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File1.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File1.Text); Application.DoEvents();
                    }
                }

                if (txt_dept_2_File2.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File2.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File2.Text); Application.DoEvents();
                    }
                }

                if (txt_dept_2_File3.Text.Trim() != "")
                {
                    if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File3.Text) == true)
                    {
                        File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File3.Text); Application.DoEvents();
                    }
                }

                //=====
                sResult = f_om_weekly_work_report.delete_Weekly_Work_Report(sReport_Date);

                //=====
                formClear();
                Application.DoEvents();

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();

                XtraMessageBox.Show("주간 업무 보고 자료가 삭제 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                XtraMessageBox.Show("삭제 권한이 없습니다....!\0\0\0\0\0", "[ 삭제 ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void formClear()
        {
            //=====
            mom_Report1.Text = "";
            mom_Plan1.Text = "";

            mom_Report2.Text = "";
            mom_Plan2.Text = "";

            mom_Report3.Text = "";
            mom_Plan3.Text = "";

            mom_Report4.Text = "";
            mom_Plan4.Text = "";

            mom_Report5.Text = "";
            mom_Plan5.Text = "";

            mom_Report6.Text = "";
            mom_Plan6.Text = "";

            mom_Car.Text = "";
            mom_liq.Text = "";
            mom_FMOLS.Text = "";

            lbl_W_Name.Text = "";

            txt_dept_1_File1.Text = "";
            txt_dept_1_File2.Text = "";
            txt_dept_1_File3.Text = "";
            txt_dept_2_File1.Text = "";
            txt_dept_2_File2.Text = "";
            txt_dept_2_File3.Text = "";

            txt_dept_1_F_Name1.Text = "";
            txt_dept_1_F_Name2.Text = "";
            txt_dept_1_F_Name3.Text = "";
            txt_dept_2_F_Name1.Text = "";
            txt_dept_2_F_Name2.Text = "";
            txt_dept_2_F_Name3.Text = "";
                    
            cmd_View1_Sales.Enabled = false;         
            cmd_View2_Sales.Enabled = false;         
            cmd_View3_Sales.Enabled = false;          
            cmd_View1_Oversea.Enabled = false;
            cmd_View2_Oversea.Enabled = false;          
            cmd_View3_Oversea.Enabled = false;

            //=====
            cmd_View1_Sales_.Enabled = false;
            cmd_View2_Sales_.Enabled = false;
            cmd_View3_Sales_.Enabled = false;
            cmd_View1_Oversea_.Enabled = false;
            cmd_View2_Oversea_.Enabled = false;
            cmd_View3_Oversea_.Enabled = false;

            //=====          
            cmd_File1_Sales_DEL.Enabled = false;           
            cmd_File2_Sales_DEL.Enabled = false;
            cmd_File3_Sales_DEL.Enabled = false;          
            cmd_File1_Oversea_DEL.Enabled = false;           
            cmd_File2_Oversea_DEL.Enabled = false;           
            cmd_File3_Oversea_DEL.Enabled = false;
           
        }

        private void frmWeekly_Work_Report_Load(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀")
            {
                //=====
                dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));

                cmd_Save.Enabled = true;
                cmd_Delete.Enabled = true;

                cmd_Save_Sales.Enabled = true;
                cmd_File_Sales.Enabled = true;
                cmd_Save_Oversea.Enabled = true;
                cmd_File_Oversea.Enabled = true;
                cmd_Save_VN.Enabled = true;
                cmd_Save_OP.Enabled = true;
                cmd_Save_Customs.Enabled = true;
                cmd_Save_IT.Enabled = true;

                //=====
                mom_Car.Properties.ReadOnly = false;
                mom_liq.Properties.ReadOnly = false;
                mom_FMOLS.Properties.ReadOnly = false;
            }            

            if (Common.comVarUser_K_Name == "황두연")
            {
                //=====
                cmd_Save_Sales.Enabled = true;
                cmd_File_Sales.Enabled = true;

                //=====
                mom_Car.Properties.ReadOnly = false;               
                mom_FMOLS.Properties.ReadOnly = false;
            }

            if (Common.comVarUser_K_Name == "전승진" || Common.comVarUser_K_Name == "이신수")
            {
                //=====
                cmd_Save_Oversea.Enabled = true;
                cmd_File_Oversea.Enabled = true;
            }

            if (Common.comVarUser_K_Name == "강환곤") cmd_Save_VN.Enabled = true;
            if (Common.comVarUser_K_Name == "판창헌") cmd_Save_Customs.Enabled = true;
            if (Common.comVarUser_K_Name == "채은아") cmd_Save_OP.Enabled = true;

            //=====
            SqlDataReader dr_1;

            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report();
            if (dr_1.HasRows)
            {
                dr_1.Read();

                dtm_Date1.Text = dr_1["REPORT_DATE"].ToString().Trim();

                cmd_Search_Click(null, null);
            }
            dr_1.Close();
        }

        private void cmd_Weekly_List_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sW_Name; 

            //=====
            SqlDataReader dr_1;

            lst_Weekly_List.Items.Clear();

            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {                    
                    sReport_Date = dr_1["REPORT_DATE"].ToString().Substring(0,4) + "-" + dr_1["REPORT_DATE"].ToString().Substring(4,2) + "-" + dr_1["REPORT_DATE"].ToString().Substring(6,2);
                    sW_Name = f_co_user.Get_USER_K_Name(dr_1["W_ID"].ToString()).Trim();

                    lst_Weekly_List.Items.Insert(0, sReport_Date + " : " + sW_Name);
                }
            }

            if (lst_Weekly_List.Visible == false)
            {
                lst_Weekly_List.SelectedIndex = 0;

                lst_Weekly_List.Location = new Point(279, 68);
                lst_Weekly_List.Visible = true;
            }
            else
            {
                lst_Weekly_List.Visible = false;
            }
        }

        private void lst_Weekly_List_DoubleClick(object sender, EventArgs e)
        {            
            string sReport_Date = "";
            
            sReport_Date = lst_Weekly_List.SelectedValue.ToString().Trim().Substring(0, 10);         
            dtm_Date1.Text = sReport_Date;
            lst_Weekly_List.Visible = false;
            cmd_Search_Click(null, null);
        }

        private void frmWeekly_Work_Report_MouseClick(object sender, MouseEventArgs e)
        {
            lst_Weekly_List.Visible = false;
        }

        private void dtm_Date1_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Date1.Text != "")
            {
                if (dtm_Date1.Text.Substring(0, 1) == "0" || dtm_Date1.Text.Substring(0, 1) == "_") dtm_Date1.EditValue = null;
            }
        }

        private void cmdNext_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }
            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");
            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report_Next(sReport_Date);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                dr_2 = f_om_weekly_work_report.get_Weekly_Work_Report(dr_1["REPORT_DATE"].ToString());
                if (dr_2.HasRows)
                {
                    dr_2.Read();

                    dtm_Date1.Text = dr_2["REPORT_DATE"].ToString();

                    mom_Report1.Text = dr_2["DEPT_1_REPORT"].ToString();
                    mom_Plan1.Text = dr_2["DEPT_1_PLAN"].ToString();

                    mom_Report2.Text = dr_2["DEPT_2_REPORT"].ToString();
                    mom_Plan2.Text = dr_2["DEPT_2_PLAN"].ToString();

                    mom_Report3.Text = dr_2["DEPT_3_REPORT"].ToString();
                    mom_Plan3.Text = dr_2["DEPT_3_PLAN"].ToString();

                    mom_Report4.Text = dr_2["DEPT_4_REPORT"].ToString();
                    mom_Plan4.Text = dr_2["DEPT_4_PLAN"].ToString();

                    mom_Report5.Text = dr_2["DEPT_5_REPORT"].ToString();
                    mom_Plan5.Text = dr_2["DEPT_5_PLAN"].ToString();

                    mom_Report6.Text = dr_2["DEPT_6_REPORT"].ToString();
                    mom_Plan6.Text = dr_2["DEPT_6_PLAN"].ToString();

                    mom_Car.Text = dr_1["CAR_SALES"].ToString();
                    mom_liq.Text = dr_1["LIQ_SALES"].ToString();
                    mom_FMOLS.Text = dr_1["FMOLS_SALES"].ToString();

                    txt_dept_1_File1.Text = dr_1["dept_1_f_name1"].ToString().Trim();
                    txt_dept_1_File2.Text = dr_1["dept_1_f_name2"].ToString().Trim();
                    txt_dept_1_File3.Text = dr_1["dept_1_f_name3"].ToString().Trim();
                    txt_dept_2_File1.Text = dr_1["dept_2_f_name1"].ToString().Trim();
                    txt_dept_2_File2.Text = dr_1["dept_2_f_name2"].ToString().Trim();
                    txt_dept_2_File3.Text = dr_1["dept_2_f_name3"].ToString().Trim();

                    if (txt_dept_1_File1.Text != "")
                        cmd_View1_Sales.Enabled = true;
                    else
                        cmd_View1_Sales.Enabled = false;

                    //=====
                    if (txt_dept_1_File2.Text != "")                
                        cmd_View2_Sales.Enabled = true;                    
                    else                    
                        cmd_View2_Sales.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_View3_Sales.Enabled = true;
                    else
                        cmd_View3_Sales.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_View1_Oversea.Enabled = true;
                    else
                        cmd_View1_Oversea.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_View2_Oversea.Enabled = true;
                    else
                        cmd_View2_Oversea.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_View3_Oversea.Enabled = true;
                    else
                        cmd_View3_Oversea.Enabled = false;

                    //=====
                    if (txt_dept_1_File1.Text != "")
                        cmd_View1_Sales_.Enabled = true;
                    else
                        cmd_View1_Sales_.Enabled = false;

                    if (txt_dept_1_File2.Text != "")
                        cmd_View2_Sales_.Enabled = true;
                    else
                        cmd_View2_Sales_.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_View3_Sales_.Enabled = true;
                    else
                        cmd_View3_Sales_.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_View1_Oversea_.Enabled = true;
                    else
                        cmd_View1_Oversea_.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_View2_Oversea_.Enabled = true;
                    else
                        cmd_View2_Oversea_.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_View3_Oversea_.Enabled = true;
                    else
                        cmd_View3_Oversea_.Enabled = false;

                    //=====
                    if (txt_dept_1_File1.Text != "")
                        cmd_File1_Sales_DEL.Enabled = true;
                    else
                        cmd_File1_Sales_DEL.Enabled = false;

                    if (txt_dept_1_File2.Text != "")
                        cmd_File2_Sales_DEL.Enabled = true;
                    else
                        cmd_File2_Sales_DEL.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_File3_Sales_DEL.Enabled = true;
                    else
                        cmd_File3_Sales_DEL.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_File1_Oversea_DEL.Enabled = true;
                    else
                        cmd_File1_Oversea_DEL.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_File2_Oversea_DEL.Enabled = true;
                    else
                        cmd_File2_Oversea_DEL.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_File3_Oversea_DEL.Enabled = true;
                    else
                        cmd_File3_Oversea_DEL.Enabled = false;

                    lbl_W_Name.Text = f_co_user.Get_USER_K_Name(dr_2["W_ID"].ToString()).Trim();
                }
                dr_2.Close();

            }           
            dr_1.Close();
        }

        private void cmdPrev_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }
            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");
            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report_Prev(sReport_Date);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                dr_2 = f_om_weekly_work_report.get_Weekly_Work_Report(dr_1["REPORT_DATE"].ToString());
                if (dr_2.HasRows)
                {
                    dr_2.Read();

                    dtm_Date1.Text = dr_2["REPORT_DATE"].ToString();

                    mom_Report1.Text = dr_2["DEPT_1_REPORT"].ToString();
                    mom_Plan1.Text = dr_2["DEPT_1_PLAN"].ToString();

                    mom_Report2.Text = dr_2["DEPT_2_REPORT"].ToString();
                    mom_Plan2.Text = dr_2["DEPT_2_PLAN"].ToString();

                    mom_Report3.Text = dr_2["DEPT_3_REPORT"].ToString();
                    mom_Plan3.Text = dr_2["DEPT_3_PLAN"].ToString();

                    mom_Report4.Text = dr_2["DEPT_4_REPORT"].ToString();
                    mom_Plan4.Text = dr_2["DEPT_4_PLAN"].ToString();

                    mom_Report5.Text = dr_2["DEPT_5_REPORT"].ToString();
                    mom_Plan5.Text = dr_2["DEPT_5_PLAN"].ToString();

                    mom_Report6.Text = dr_2["DEPT_6_REPORT"].ToString();
                    mom_Plan6.Text = dr_2["DEPT_6_PLAN"].ToString();

                    mom_Car.Text = dr_1["CAR_SALES"].ToString();
                    mom_liq.Text = dr_1["LIQ_SALES"].ToString();
                    mom_FMOLS.Text = dr_1["FMOLS_SALES"].ToString();

                    txt_dept_1_File1.Text = dr_1["dept_1_f_name1"].ToString().Trim();
                    txt_dept_1_File2.Text = dr_1["dept_1_f_name2"].ToString().Trim();
                    txt_dept_1_File3.Text = dr_1["dept_1_f_name3"].ToString().Trim();
                    txt_dept_2_File1.Text = dr_1["dept_2_f_name1"].ToString().Trim();
                    txt_dept_2_File2.Text = dr_1["dept_2_f_name2"].ToString().Trim();
                    txt_dept_2_File3.Text = dr_1["dept_2_f_name3"].ToString().Trim();

                    if (txt_dept_1_File1.Text != "")
                        cmd_View1_Sales.Enabled = true;
                    else
                        cmd_View1_Sales.Enabled = false;

                    if (txt_dept_1_File2.Text != "")
                        cmd_View2_Sales.Enabled = true;
                    else
                        cmd_View2_Sales.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_View3_Sales.Enabled = true;
                    else
                        cmd_View3_Sales.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_View1_Oversea.Enabled = true;
                    else
                        cmd_View1_Oversea.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_View2_Oversea.Enabled = true;
                    else
                        cmd_View2_Oversea.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_View3_Oversea.Enabled = true;
                    else
                        cmd_View3_Oversea.Enabled = false;

                    //=====
                    if (txt_dept_1_File1.Text != "")
                        cmd_View1_Sales_.Enabled = true;
                    else
                        cmd_View1_Sales_.Enabled = false;

                    if (txt_dept_1_File2.Text != "")
                        cmd_View2_Sales_.Enabled = true;
                    else
                        cmd_View2_Sales_.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_View3_Sales_.Enabled = true;
                    else
                        cmd_View3_Sales_.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_View1_Oversea_.Enabled = true;
                    else
                        cmd_View1_Oversea_.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_View2_Oversea_.Enabled = true;
                    else
                        cmd_View2_Oversea_.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_View3_Oversea_.Enabled = true;
                    else
                        cmd_View3_Oversea_.Enabled = false;

                    //=====
                    if (txt_dept_1_File1.Text != "")
                        cmd_File1_Sales_DEL.Enabled = true;
                    else
                        cmd_File1_Sales_DEL.Enabled = false;

                    if (txt_dept_1_File2.Text != "")
                        cmd_File2_Sales_DEL.Enabled = true;
                    else
                        cmd_File2_Sales_DEL.Enabled = false;

                    if (txt_dept_1_File3.Text != "")
                        cmd_File3_Sales_DEL.Enabled = true;
                    else
                        cmd_File3_Sales_DEL.Enabled = false;

                    if (txt_dept_2_File1.Text != "")
                        cmd_File1_Oversea_DEL.Enabled = true;
                    else
                        cmd_File1_Oversea_DEL.Enabled = false;

                    if (txt_dept_2_File2.Text != "")
                        cmd_File2_Oversea_DEL.Enabled = true;
                    else
                        cmd_File2_Oversea_DEL.Enabled = false;

                    if (txt_dept_2_File3.Text != "")
                        cmd_File3_Oversea_DEL.Enabled = true;
                    else
                        cmd_File3_Oversea_DEL.Enabled = false;

                    lbl_W_Name.Text = f_co_user.Get_USER_K_Name(dr_2["W_ID"].ToString()).Trim();
                }
                dr_2.Close();

            }
            dr_1.Close();
        }
        
        private void cmd_Close_Report_Click(object sender, EventArgs e)
        {
            pnl_Report_View.Visible = false;
        }

        private void pnl_Report_View_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Report_View_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Report_View.Left += e.X - PanelMouseDownLocation.X;
                pnl_Report_View.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void lbl_Dept1_DoubleClick(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept1.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            lbl_1.Text = "[ 전주 업무 보고 ]";
            lbl_2.Text = "[ 업무 계획 또는 베트남 영업 ]";
            mem_Report_View.Text = mom_Report1.Text;
            mem_Plan_View.Text = mom_Plan1.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
         
            //=====
            if (cmd_View1_Sales.Enabled == true)
                cmd_View1.Enabled = true;
            else
                cmd_View1.Enabled = false;

            if (cmd_View2_Sales.Enabled == true)
                cmd_View2.Enabled = true;
            else
                cmd_View2.Enabled = false;

            if (cmd_View3_Sales.Enabled == true)
                cmd_View3.Enabled = true;
            else
                cmd_View3.Enabled = false;              
            

        }

        private void lbl_Dept2_DoubleClick(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept2.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            lbl_1.Text = "[ 전주 업무 보고 ]";
            lbl_2.Text = "[ 업무 계획 또는 베트남 영업 ]";
            mem_Report_View.Text = mom_Report2.Text;
            mem_Plan_View.Text = mom_Plan2.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;

            //=====
            if (cmd_View1_Oversea.Enabled == true)
                cmd_View1.Enabled = true;
            else
                cmd_View1.Enabled = false;

            if (cmd_View2_Oversea.Enabled == true)
                cmd_View2.Enabled = true;
            else
                cmd_View2.Enabled = false;

            if (cmd_View3_Oversea.Enabled == true)
                cmd_View3.Enabled = true;
            else
                cmd_View3.Enabled = false;              
        }

        private void lbl_Dept3_DoubleClick(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept3.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            lbl_1.Text = "[ 전주 업무 보고 ]";
            lbl_2.Text = "[ 업무 계획 또는 베트남 영업 ]";
            mem_Report_View.Text = mom_Report3.Text;
            mem_Plan_View.Text = mom_Plan3.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }       

        private void lbl_Dept6_DoubleClick(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept6.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            lbl_1.Text = "[ 전주 업무 보고 ]";
            lbl_2.Text = "[ 업무 계획 또는 베트남 영업 ]";
            mem_Report_View.Text = mom_Report6.Text;
            mem_Plan_View.Text = mom_Plan6.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void lbl_Dept5_DoubleClick_1(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept5.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            mem_Report_View.Text = mom_Report5.Text;
            mem_Plan_View.Text = mom_Plan5.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void lbl_Dept4_DoubleClick_1(object sender, EventArgs e)
        {
            lbl_View_Title.Text = "[ " + lbl_Dept4.Text.Trim().Replace("\r\n", "") + " 주간 영업 업무 보고 ]";
            mem_Report_View.Text = mom_Report4.Text;
            mem_Plan_View.Text = mom_Plan4.Text;
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void cmd_Save_Sales_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_Sales(sReport_Date, "영업팀", mom_Report1.Text.Trim(), mom_Plan1.Text.Trim(), mom_Car.Text.Trim(), mom_FMOLS.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void create_Meeting_Date()
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1;

            //===== 먼저 Report 요일 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            dr_1 = f_om_weekly_work_report.get_Weekly_Work_Report(sReport_Date);
            if (!dr_1.HasRows)
            {
                sResult = f_om_weekly_work_report.save_Weekly_Work_Report_Date_Create(sReport_Date);
            }
            dr_1.Close();
        }

        private void cmd_Save_Oversea_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_1(sReport_Date, "해외영업팀", mom_Report2.Text.Trim(), mom_Plan2.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void cmd_Save_VN_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_1(sReport_Date, "베트남 지사", mom_Report3.Text.Trim(), mom_Plan3.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void cmd_Save_Customs_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_1(sReport_Date, "관세팀", mom_Report4.Text.Trim(), mom_Plan4.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void cmd_Save_OP_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_1(sReport_Date, "업무팀", mom_Report5.Text.Trim(), mom_Plan5.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void cmd_Save_IT_Click(object sender, EventArgs e)
        {
            //=====
            string sReport_Date, sResult;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 먼저 Report 요일 없으면 생성하기
            sReport_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");

            create_Meeting_Date();

            //===== Update 하기
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_1(sReport_Date, "전산팀", mom_Report6.Text.Trim(), mom_Plan6.Text.Trim());

            XtraMessageBox.Show("주간 업무 보고 자료가 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            cmd_Search_Click(null, null);
        }

        private void lbl_Liq_DoubleClick(object sender, EventArgs e)
        {
            //=====
            lbl_View_Title.Text = lbl_Liq.Text;
            lbl_1.Text = "";
            lbl_2.Text = "";
            mem_Report_View.Text = mom_liq.Text.Trim();
            mem_Plan_View.Text = "";
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void lbl_FMOLS_DoubleClick(object sender, EventArgs e)
        {
            //=====
            lbl_View_Title.Text = lbl_FMOLS.Text;
            lbl_1.Text = "";
            lbl_2.Text = "";
            mem_Report_View.Text = mom_FMOLS.Text.Trim();
            mem_Plan_View.Text = "";
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void lbl_Car_DoubleClick(object sender, EventArgs e)
        {
            //=====
            lbl_View_Title.Text = lbl_Car.Text;
            lbl_1.Text = "";
            lbl_2.Text = "";
            mem_Report_View.Text = mom_Car.Text.Trim();
            mem_Plan_View.Text = "";
            pnl_Report_View.Location = new Point(10, 10);
            pnl_Report_View.Anchor = AnchorStyles.None;
            pnl_Report_View.Visible = true;
        }

        private void cmd_File_Sales_Click(object sender, EventArgs e)
        {
           
            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            pnl_FileUpload_Sales.Location = new Point(391, 121);
            pnl_FileUpload_Sales.Visible = true; 


        }      

        private void cmd_FileUpload_Close_Click(object sender, EventArgs e)
        {
            pnl_FileUpload_Sales.Visible = false;
            pnl_FileUpload_Oversea.Visible = false; 
        }

        private void cmd_File_Oversea_Click(object sender, EventArgs e)
        {
            
            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            pnl_FileUpload_Oversea.Location = new Point(388, 292);
            pnl_FileUpload_Oversea.Visible = true; 
        }

        private void cmd_File1_Sales_Click(object sender, EventArgs e)
        {
            if (txt_dept_1_File1.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {                  
                    txt_dept_1_File1.Text = _fileDialog.FileName;
                    txt_dept_1_F_Name1.Text = _fileDialog.SafeFileName;                  
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_FileSave_Sales_Click(object sender, EventArgs e)
        {
            //=====
            string sDocument_Dir, sSourceFile, sDestFile, sResult, sReport_Date;
            string sUpload_DIR = "", sCustoms_DIR = "", sNew_File_Name1 = "", sNew_File_Name2 = "", sNew_File_Name3 = "";
            int iFile_Number;

            //=====
            sDocument_Dir = sDocument_Path + dtm_Date1.Text.Replace("-", "").Replace("_", "");

            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            //=====
            if (sReport_Date == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            if (txt_dept_1_File1.Text.Trim() == "" && txt_dept_1_File2.Text.Trim() == "" && txt_dept_1_File3.Text.Trim() == "")
            {
                XtraMessageBox.Show("업로드할 파일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);              
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("파일을 업로드 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            if (File.Exists(sDocument_Dir) == false) Directory.CreateDirectory(sDocument_Dir);

            //===== CI/PL Image 저장
            if (txt_dept_1_F_Name1.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name1 = "WWR_" + txt_dept_1_F_Name1.Text.Trim();
                sSourceFile = txt_dept_1_File1.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name1;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name1.Text.Trim();
                    sNew_File_Name1 = "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name1.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);                               
            }

            if (txt_dept_1_F_Name2.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name2 = "WWR_" + txt_dept_1_F_Name2.Text.Trim();
                sSourceFile = txt_dept_1_File2.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name2;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name2.Text.Trim();
                    sNew_File_Name2 = "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name2.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);
            }

            if (txt_dept_1_F_Name3.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name3 = "WWR_" + txt_dept_1_F_Name3.Text.Trim();
                sSourceFile = txt_dept_1_File3.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name3;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name3.Text.Trim();
                    sNew_File_Name3 = "WWR_" + iFile_Number.ToString() + txt_dept_1_F_Name3.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);
            }

            //===== File Upload Update
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File(sReport_Date, "영업팀", sUpload_DIR, sNew_File_Name1, sNew_File_Name2, sNew_File_Name3);

            XtraMessageBox.Show("파일이 업로드 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            pnl_FileUpload_Sales.Visible = false;
            pnl_FileUpload_Oversea.Visible = false; 

            cmd_Search_Click(null, null);

        }

        private void cmd_File2_Sales_Click(object sender, EventArgs e)
        {
            if (txt_dept_1_File2.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_dept_1_File2.Text = _fileDialog.FileName;
                    txt_dept_1_F_Name2.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_File3_Sales_Click(object sender, EventArgs e)
        {
            if (txt_dept_1_File3.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_dept_1_File3.Text = _fileDialog.FileName;
                    txt_dept_1_F_Name3.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_File1_Oversea_Click(object sender, EventArgs e)
        {
            if (txt_dept_2_File1.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_dept_2_File1.Text = _fileDialog.FileName;
                    txt_dept_2_F_Name1.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_File2_Oversea_Click(object sender, EventArgs e)
        {
            if (txt_dept_2_File2.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_dept_2_File2.Text = _fileDialog.FileName;
                    txt_dept_2_F_Name2.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_File3_Oversea_Click(object sender, EventArgs e)
        {
            if (txt_dept_2_File3.Text.Trim() == "")
            {
                OpenFileDialog _fileDialog = new OpenFileDialog();
                _fileDialog.Title = "[ File ]";
                _fileDialog.Filter = "All File|*.*";

                if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    txt_dept_2_File3.Text = _fileDialog.FileName;
                    txt_dept_2_F_Name3.Text = _fileDialog.SafeFileName;
                }
            }
            else
            {
                XtraMessageBox.Show("이미 파일이 등록되어 있습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_View1_Sales_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_1_File1.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_1_File1.Text);
            }
        }

        private void cmd_View2_Sales_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_1_File2.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_1_File2.Text);
            }
        }

        private void cmd_View3_Sales_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_1_File3.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_1_File3.Text);
            }
        }

        private void cmd_View1_Oversea_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_2_File1.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_2_File1.Text);
            }
        }

        private void cmd_View2_Oversea_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_2_File2.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_2_File2.Text);
            }
        }

        private void cmd_View3_Oversea_Click(object sender, EventArgs e)
        {
            string sReport_Date, sDocument_Dir;

            //===== 네트워크 접속으로 가져오기
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            sDocument_Dir = sDocument_Path + sReport_Date + @"\";

            if (File.Exists(sDocument_Dir + txt_dept_2_File3.Text) == true)
            {
                //=====
                System.Diagnostics.Process.Start(sDocument_Dir + txt_dept_2_File3.Text);
            }
        }

        private void cmd_FileSave_Oversea_Click(object sender, EventArgs e)
        {
            //=====
            string sDocument_Dir, sSourceFile, sDestFile, sResult, sReport_Date;
            string sUpload_DIR = "", sNew_File_Name1 = "", sNew_File_Name2 = "", sNew_File_Name3 = "";
            int iFile_Number;

            //=====
            sDocument_Dir = sDocument_Path + dtm_Date1.Text.Replace("-", "").Replace("_", "");

            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            //=====
            if (sReport_Date == "")
            {
                XtraMessageBox.Show("주간 업무 보고일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            if (txt_dept_2_File1.Text.Trim() == "" && txt_dept_2_File2.Text.Trim() == "" && txt_dept_2_File3.Text.Trim() == "")
            {
                XtraMessageBox.Show("업로드할 파일이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("파일을 업로드 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            if (File.Exists(sDocument_Dir) == false) Directory.CreateDirectory(sDocument_Dir);

            //===== CI/PL Image 저장
            if (txt_dept_2_F_Name1.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name1 = "WWR_" + txt_dept_2_F_Name1.Text.Trim();
                sSourceFile = txt_dept_2_File1.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name1;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name1.Text.Trim();
                    sNew_File_Name1 = "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name1.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);
            }

            if (txt_dept_2_F_Name2.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name2 = "WWR_" + txt_dept_2_F_Name2.Text.Trim();
                sSourceFile = txt_dept_2_File2.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name2;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name2.Text.Trim();
                    sNew_File_Name2 = "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name2.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);
            }

            if (txt_dept_2_F_Name3.Text.Trim() != "")
            {
                sUpload_DIR = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sNew_File_Name3 = "WWR_" + txt_dept_2_F_Name3.Text.Trim();
                sSourceFile = txt_dept_2_File3.Text.Trim();
                sDestFile = sDocument_Dir + @"\" + sNew_File_Name3;

                //===== 중복 파일명인 경우 파일명 수정
                iFile_Number = 1;
                while (File.Exists(sDestFile))
                {
                    sDestFile = sDocument_Dir + @"\" + "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name3.Text.Trim();
                    sNew_File_Name3 = "WWR_" + iFile_Number.ToString() + txt_dept_2_F_Name3.Text.Trim();
                    iFile_Number++;
                }

                File.Copy(sSourceFile, sDestFile, true);
            }

            //===== File Upload Update
            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File(sReport_Date, "해외영업팀", sUpload_DIR, sNew_File_Name1, sNew_File_Name2, sNew_File_Name3);

            XtraMessageBox.Show("파일이 업로드 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            pnl_FileUpload_Sales.Visible = false;
            pnl_FileUpload_Oversea.Visible = false;

            cmd_Search_Click(null, null);
        }

        private void cmd_File1_Sales_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File1.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File1.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_1_1");
     
            //=====
            cmd_Search_Click(null, null);

        }

        private void cmd_File2_Sales_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File2.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File2.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_1_2");

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_File3_Sales_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File3.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_1_File3.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_1_3");

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_File1_Oversea_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File1.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File1.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_2_1");

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_File2_Oversea_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File2.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File2.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_2_2");

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_File3_Oversea_DEL_Click(object sender, EventArgs e)
        {
            string sReport_Date, sResult;

            //=====
            sReport_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete File...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            if (File.Exists(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File3.Text) == true)
            {
                File.Delete(sDocument_Path + sReport_Date + @"\" + txt_dept_2_File3.Text); Application.DoEvents();
            }

            sResult = f_om_weekly_work_report.update_Weekly_Work_Report_File_Del(sReport_Date, "File_2_3");

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_View1_Click(object sender, EventArgs e)
        {
            if (lbl_View_Title.Text.Trim() == "[ 영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View1_Sales_Click(null, null);
            }
            else if (lbl_View_Title.Text.Trim() == "[ 해외영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View1_Oversea_Click(null, null);
            }
        }

        private void cmd_View2_Click(object sender, EventArgs e)
        {
            if (lbl_View_Title.Text.Trim() == "[ 영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View2_Sales_Click(null, null);
            }
            else if (lbl_View_Title.Text.Trim() == "[ 해외영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View2_Oversea_Click(null, null);
            }
        }

        private void cmd_View3_Click(object sender, EventArgs e)
        {
            if (lbl_View_Title.Text.Trim() == "[ 영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View3_Sales_Click(null, null);
            }
            else if (lbl_View_Title.Text.Trim() == "[ 해외영업팀 주간 영업 업무 보고 ]")
            {
                cmd_View3_Oversea_Click(null, null);
            }
        }

        

        

        




    }
}