using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.IO;

using DevExpress.XtraEditors;
using DevExpress.XtraReports.UI;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.SQL;
using OMS.Report;

namespace OMS.Form
{
    public partial class frmOM_Expense_Input : DevExpress.XtraEditors.XtraForm
    {
        public frmOM_Expense_Input()
        {
            //=====
            InitializeComponent();
        }


        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }

        private void frmOM_Expense_Input_Shown(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1;

            //=====
            dr_1 = f_co_dept.get_Dept_1();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    cbo_Dept.Properties.Items.Add(dr_1["DEPT_NAME"].ToString().Trim());
                }
            }
            dr_1.Close();

            dr_1 = f_co_position.get_Position_1();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    cbo_Position.Properties.Items.Add(dr_1["POSITION_NAME"].ToString().Trim());
                }
            }
            dr_1.Close();

            cbo_Dept.Text = Common.comVarUserDEPT;
            cbo_Position.Text = Common.comVarUserPosition;

            lbl_Name.Text = Common.comVarUser_K_Name + "  (인)";

            lbl_Expense_No.Text = "";

            txt_Amount.Focus();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sExpense_No, sResult, sIssue_Date, sAmount;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("일시(날짜) 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            if (txt_Amount.Text.Trim() == "" || cbo_Dept.Text == "" || cbo_Position.Text == "" || txt_Subject.Text.Trim() == "" || txt_Customer.Text.Trim() == "" || mom_Remark.Text.Trim() == "")
            {
                XtraMessageBox.Show("지출품의 내용이 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Amount.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1;

            //=====
            sIssue_Date = dtm_Date1.Text.Replace("-", "").Replace("_", "");
            sAmount = txt_Amount.Text.Replace(",", "");

            //=====
            sExpense_No = "";

            dr_1 = f_om_expense.get_OM_Expense(lbl_Expense_No.Text.Trim());
            if (!dr_1.HasRows)
            {
                //===== 저장
                DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    dr_1.Close();
                    return;
                }

                sExpense_No = f_co_set_no_1.getSet_No("OM_EXPENSE");

                sResult = f_om_expense.save_OM_Expense(sExpense_No, sIssue_Date, sAmount, txt_Subject.Text.Trim(), txt_Customer.Text.Trim(), mom_Remark.Text.Trim(), cbo_Dept.Text, cbo_Position.Text);

                lbl_Expense_No.Text = sExpense_No; 
                Application.DoEvents();

                cmd_Search_Click(null, null);

                XtraMessageBox.Show("지출품의 번호 : " + sExpense_No + " 저장 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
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

                sExpense_No = lbl_Expense_No.Text.Trim();

                sResult = f_om_expense.update_OM_Expense(sExpense_No, sIssue_Date, sAmount, txt_Subject.Text.Trim(), txt_Customer.Text.Trim(), mom_Remark.Text.Trim(), cbo_Dept.Text, cbo_Position.Text);

                Application.DoEvents();

                cmd_Search_Click(null, null);

                XtraMessageBox.Show("지출품의 번호 : " + sExpense_No + " 수정 되었습니다...!\0\0\0\0\0", "[ 완료 ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            dr_1.Close();

            //=====
            
        }

        private void cmd_New_Input_Click(object sender, EventArgs e)
        {
            //=====
            lbl_Expense_No.Text = "";
            txt_Amount.Text = "";
            txt_Subject.Text = "";
            txt_Customer.Text = "";
            mom_Remark.Text = "";

            txt_Amount.Focus();
        }

        private void formClear()
        {
            //=====
            dtm_Date1.Text = "";
            txt_Amount.Text = "";
            txt_Subject.Text = "";
            txt_Customer.Text = "";
            mom_Remark.Text = "";

            cbo_Dept.Text = Common.comVarUserDEPT;
            cbo_Position.Text = Common.comVarUserPosition;

            lbl_Name.Text = Common.comVarUser_K_Name;
        }

        private void dtm_Date1_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Date1.Text != "")
            {
                if (dtm_Date1.Text.Substring(0, 1) == "0" || dtm_Date1.Text.Substring(0, 1) == "_") dtm_Date1.EditValue = null;
            }
        }

        private void frmOM_Expense_Input_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = Common.comVarUserDate;

            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "임원" || Common.comVarUserDEPT == "포맨관리")
            {
                lbl_Line.Visible = true;
                pic_Arrow.Visible = true;
                pnl_Account.Visible = true;
            }
            Application.DoEvents();
        }

        private void cmd_Go_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            frmOM_Expense_Search _frm = new frmOM_Expense_Search();
            _frm.MdiParent = this.MdiParent;
            _frm.Show();

            _frm.dtm_Date1.Text = dtm_Date1.Text.Trim();
            _frm.dtm_Date2.Text = dtm_Date1.Text.Trim();

            _frm.cmd_Search_Click(null, null);

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void txt_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Amount_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Amount.Text = Common.convert_Number_Format(txt_Amount.Text);
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sExpense_No;

            //=====
            SqlDataReader dr_1;

            //=====
            formClear(); Application.DoEvents();

            //=====
            sExpense_No = lbl_Expense_No.Text.Trim();

            //=====
            dr_1 = f_om_expense.get_OM_Expense(sExpense_No);
            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();

                dtm_Date1.Text = dr_1["ISSUE_DATE"].ToString();
                txt_Amount.Text = Common.convert_Number_Format(dr_1["AMOUNT"].ToString());
                cbo_Dept.Text = dr_1["U_DEPT"].ToString();
                cbo_Position.Text = dr_1["U_POSI"].ToString();
                txt_Subject.Text = dr_1["SUBJECT"].ToString();
                txt_Customer.Text = dr_1["CUSTOMER"].ToString();
                mom_Remark.Text = dr_1["REMARK"].ToString(); 
            }
            dr_1.Close();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("삭제 하시겠습니까...?\0\0\0\0\0", "[ 삭제 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sResult = f_om_expense.delete_OM_Expense(lbl_Expense_No.Text);

            //=====
            formClear(); 
            lbl_Expense_No.Text = "";
            dtm_Date1.Text = Common.comVarUserDate;
            Application.DoEvents();

            txt_Amount.Focus();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //=====
            string sDate, sMM, sDD;

            //=====
            if (lbl_Expense_No.Text.Trim() != "")
            {
                OM_Expense rp = new OM_Expense();
                ReportPrintTool rt = new ReportPrintTool(rp);
                rp.PaperKind = System.Drawing.Printing.PaperKind.A4;

                //=====
                sDate = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
                sMM = int.Parse(sDate.Substring(4, 2)).ToString("#0");
                sDD = int.Parse(sDate.Substring(6, 2)).ToString("#0");

                rp.xr_Expense_No.Text = lbl_Expense_No.Text.Trim();
                rp.xr_Issue_Date.Text = sDate.Substring(0, 4) + "년 " + sMM + "월 " + sDD + "일";
                rp.xr_Amount.Text = txt_Amount.Text.Trim();
                rp.xr_DEPT.Text = cbo_Dept.Text.Trim();
                rp.xr_Position.Text = cbo_Position.Text.Trim();
                rp.xr_Subject.Text = txt_Subject.Text.Trim();
                rp.xr_Customer.Text = txt_Customer.Text.Trim();
                rp.xr_Remark.Text = mom_Remark.Text.Trim();
                rp.xr_Name.Text = lbl_Name.Text.Trim();

                rp.ShowPreview();
            }
        }

        private void pop_Acc_Code_Properties_Popup(object sender, EventArgs e)
        {

        }

        



    }
}