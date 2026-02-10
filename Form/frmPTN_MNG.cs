using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.Form;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using System.Text.RegularExpressions;

namespace OMS.Form
{
    public partial class frmPTN_MNG : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();

        public frmPTN_MNG()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private void CreateTable()
        {
            //=====
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("pic", typeof(string));
            _tbl.Columns.Add("email", typeof(string));
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Clear_Click(object sender, EventArgs e)
        {
            //=====
            txt_PTN_Name.Text = "";
            pop_Nation_ID.Text = ""; txt_Nation_Name.Text = "";
            txt_PIC.Text = ""; txt_EMail.Text = "";

            Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;
            string sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" || pop_Nation_ID.Text.Trim() == "" || txt_Nation_Name.Text.Trim() == "" || txt_PIC.Text.Trim() == "" || txt_EMail.Text.Trim() == "")
            {
                XtraMessageBox.Show("저장 조건이 충분하지 않습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            SqlDataReader dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_1(txt_EMail.Text.Trim(), "");
            if (dr_1.HasRows)
            {
                dr_1.Close();
                XtraMessageBox.Show("동일한 Mail 주소가 존재합니다.  다시 확인 바랍니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_EMail.Focus();
                return;
            }
            dr_1.Close();

            //if(!IsValidEmail(txt_EMail.Text.Trim()))
            //{
            //    XtraMessageBox.Show("이메일 주소 형식이 잘못되었습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    txt_EMail.Focus();
            //    return;
            //}

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();
            sNation_ID = pop_Nation_ID.Text.Trim();
            sNation_Name = txt_Nation_Name.Text.Trim();
            sPIC = txt_PIC.Text.Trim();
            sEMail = txt_EMail.Text.Trim();

            //=====
            sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body(sPTN_Name, sNation_ID, sPIC);

            //=====
            sResult = f_om_ptn_mail_body.save_PTN_Mail_Body(sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail);

            //=====
            cmd_Clear_Click(null, null);

            //=====
            txt_PTN_Name.Text = sPTN_Name;
            pop_Nation_ID.Text = sNation_ID;
            txt_Nation_Name.Text = sNation_Name;

            cmd_Search_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }
        
        //===== 이메일 주소 체크
        public bool IsValidEmail(string email)
        {
            //bool valid = Regex.IsMatch(email, @"[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?\.)+[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?");
            //return valid;

            Regex regex = new Regex(@"^([0-9a-zA-Z]+)@([0-9a-zA-Z]+)(\.[0-9a-zA-Z]+){1,}$");             
 
            return regex.IsMatch(email);
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;
            string sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" || pop_Nation_ID.Text.Trim() == "" || txt_PIC.Text.Trim() == "")
            {
                XtraMessageBox.Show("삭제 조건이 충분하지 않습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();
            sNation_ID = pop_Nation_ID.Text.Trim();
            sNation_Name = txt_Nation_Name.Text.Trim();
            sPIC = txt_PIC.Text.Trim();
            sEMail = txt_EMail.Text.Trim();

            //=====
            sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body(sPTN_Name, sNation_ID, sPIC);

            //=====
            cmd_Clear_Click(null, null);

            //=====
            txt_PTN_Name.Text = sPTN_Name;
            pop_Nation_ID.Text = sNation_ID;
            txt_Nation_Name.Text = sNation_Name;

            cmd_Search_Click(null, null);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSearch_Condition = "ALL";
            string sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            //=====
            if (txt_PTN_Name.Text.Trim() != "" && pop_Nation_ID.Text.Trim() == "") sSearch_Condition = "Partner Name";
            if (txt_PTN_Name.Text.Trim() == "" && pop_Nation_ID.Text.Trim() != "") sSearch_Condition = "Nation ID";
            if (txt_PTN_Name.Text.Trim() != "" && pop_Nation_ID.Text.Trim() != "") sSearch_Condition = "Partner_Nation";

            //=====
            SqlDataReader dr_1 = null;

            if (sSearch_Condition == "ALL") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body("");
            if (sSearch_Condition == "Partner Name") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(txt_PTN_Name.Text.Trim());
            if (sSearch_Condition == "Nation ID") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_Nation(pop_Nation_ID.Text.Trim(), "");
            if (sSearch_Condition == "Partner_Nation") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(txt_PTN_Name.Text.Trim(), pop_Nation_ID.Text.Trim());

            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sNation_ID = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
                    sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sPIC = dr_1["PIC"].ToString().Trim();
                    sEMail = dr_1["EMAIL"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_PIC, string sArg_EMail)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;
            dt_row["ptn_name"] = sArg_PTN_Name;
            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_EMail;
            
            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {

        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sPIC = "", sEMail = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            
            cmd_Clear_Click(null, null);

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                sNation_ID = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString();
                sNation_Name = grd_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString();
                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sPIC = grd_List_View.GetRowCellValue(iRowHandle, "pic").ToString();
                sEMail = grd_List_View.GetRowCellValue(iRowHandle, "email").ToString();

                txt_PTN_Name.Text = sPTN_Name;
                pop_Nation_ID.Text = sNation_ID;
                txt_Nation_Name.Text = sNation_Name;
                txt_PIC.Text = sPIC;
                txt_EMail.Text = sEMail;
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_Nation_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Nation_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();
            
            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();    
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ NATION CODE ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    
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
                case "[ NATION CODE ]": { pop_Nation_ID.Text = sCode; break; }
                
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void pop_Nation_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Nation_ID.Text.Trim() == "")
            {
                txt_Nation_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_nation.get_Nation_1(pop_Nation_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Nation_Name.Text = dr_1["NATION_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Nation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Nation_ID.Text = "";
                txt_Nation_Name.Text = "";
            }
            dr_1.Close();
        }

        

        
    }
}