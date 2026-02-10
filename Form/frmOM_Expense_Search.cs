using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

using DevExpress.XtraEditors;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmOM_Expense_Search : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_POPUP = new DataTable();

        public frmOM_Expense_Search()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("issue_date", typeof(string));
            _tbl.Columns.Add("expense_no", typeof(string));
            _tbl.Columns.Add("customer", typeof(string));
            _tbl.Columns.Add("subject", typeof(string));
            _tbl.Columns.Add("remark", typeof(string));
            _tbl.Columns.Add("amount", typeof(string));
            _tbl.Columns.Add("dept", typeof(string));
            _tbl.Columns.Add("position", typeof(string));
            _tbl.Columns.Add("w_name", typeof(string));
            
            return _tbl;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void dtm_Date1_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Date1.Text != "")
            {
                if (dtm_Date1.Text.Substring(0, 1) == "0" || dtm_Date1.Text.Substring(0, 1) == "_") dtm_Date1.EditValue = null;
            }
        }

        private void dtm_Date2_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Date2.Text != "")
            {
                if (dtm_Date2.Text.Substring(0, 1) == "0" || dtm_Date2.Text.Substring(0, 1) == "_") dtm_Date2.EditValue = null;
            }
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {

        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sDate_1, sDate_2;
            string sIssue_Date, sExpense_No, sCustomer, sSubject, sAmount, sDept, sPosition, sRemark, sW_ID, sW_Name;

            //=====
            sDate_1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate_2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate_1 == "" || sDate_2 == "")
            {
                XtraMessageBox.Show("일시(날짜) 가 존재하지 않습니다...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); grd_List.DataSource = null; Application.DoEvents();

            //=====
            if (pop_FM_ID.Text.Trim() == "") 
                dr_1 = f_om_expense.get_OM_Expense(sDate_1, sDate_2);
            else
                dr_1 = f_om_expense.get_OM_Expense(sDate_1, sDate_2, pop_FM_ID.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sIssue_Date = dr_1["ISSUE_DATE"].ToString().Trim();
                    sExpense_No = dr_1["EXPENSE_NO"].ToString().Trim();
                    sCustomer = dr_1["CUSTOMER"].ToString().Trim();
                    sSubject = dr_1["SUBJECT"].ToString().Trim();
                    sAmount = dr_1["AMOUNT"].ToString().Trim();
                    sDept = dr_1["U_DEPT"].ToString().Trim();
                    sPosition = dr_1["U_POSI"].ToString().Trim();
                    sRemark = dr_1["REMARK"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();

                    sW_Name = Common.get_Table_Field_Name_String("F_CO_USER", "USER_ID", sW_ID, "USER_KNAME");

                    //=====
                    display_Grid_DataSet(sIssue_Date, sExpense_No, sCustomer, sSubject, sAmount, sDept, sPosition, sRemark, sW_Name);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.Columns["w_name"].GroupIndex = 1;
            //grd_Row_Material_View.Columns["iss_date"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;
            grd_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Grid_DataSet(string sArg_Issue_Date, string sArg_Expense_No, string sArg_Customer, string sArg_Subject, string sArg_Amount, string sArg_DEPT, string sArg_Position,
                                          string sArg_Remark, string sArg_W_Name)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["issue_date"] = Common.convert_8_DateTime(sArg_Issue_Date);
            dt_row["expense_no"] = sArg_Expense_No;
            dt_row["customer"] = sArg_Customer;
            dt_row["subject"] = sArg_Subject;
            dt_row["amount"] = Common.convert_Number_Format(sArg_Amount);
            dt_row["dept"] = sArg_DEPT;
            dt_row["position"] = sArg_Position;
            dt_row["remark"] = sArg_Remark;
            dt_row["w_name"] = sArg_W_Name;
            
            _tbl.Rows.Add(dt_row);
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sField_Name, sExpense_No;

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                //=====
                sExpense_No = grd_List_View.GetRowCellValue(iRowHandle, "expense_no").ToString();

                frmOM_Expense_Input _frm = new frmOM_Expense_Input();
                _frm.MdiParent = this.MdiParent;
                _frm.Show();
                Application.DoEvents();

                _frm.lbl_Expense_No.Text = sExpense_No;
                _frm.cmd_Search_Click(null, null);
                _frm.lbl_Name.Focus();

                Application.DoEvents();
            }
        }

        private void cmd_Make_Expense_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            frmOM_Expense_Input _frm = new frmOM_Expense_Input();
            _frm.MdiParent = this.MdiParent;
            _frm.Show();

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_FM_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ FM Man USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ FM Man USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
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

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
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
                case "[ FM Man USER CODE ]": { pop_FM_ID.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void pop_FM_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_ID.Text.Trim() == "") { txt_FM_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_FM_ID.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_FM_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("해당 사원 ID 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_ID.Text = "";
                txt_FM_Name.Text = "";
            }
            dt_POPUP.Dispose();
        }

        private void frmOM_Expense_Search_Shown(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "임원")
            {
                pop_FM_ID.Enabled = true;
            }
            else
            {
                pop_FM_ID.Enabled = false;
            }

            pop_FM_ID.Text = Common.comVarUserID;
            txt_FM_Name.Text = Common.comVarUser_K_Name;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }



    }
}