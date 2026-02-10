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
using System.Data.SqlClient;
using OMS.SQL;
using F_LOGIS_CODE.SQL;

namespace OMS.Form
{
    public partial class frmCop_Card_Input : DevExpress.XtraEditors.XtraForm
    {
        DataTable _tbl = new DataTable();
        DataTable dt_Cust;
        SqlDataReader dr_1;

        public frmCop_Card_Input()
        {
            InitializeComponent();

            grd_List.DataSource = CreateTable();
        }

        private void mem_Desc_Properties_EditValueChanged(object sender, EventArgs e)
        {

        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("iss_date", typeof(string));
            _tbl.Columns.Add("card_category", typeof(string));
            _tbl.Columns.Add("card_division", typeof(string));
            _tbl.Columns.Add("card_number", typeof(string));
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cop_name", typeof(string));
            _tbl.Columns.Add("cop_pic", typeof(string));
            _tbl.Columns.Add("cop_use", typeof(string));
            _tbl.Columns.Add("amount", typeof(string));
            _tbl.Columns.Add("use_reason", typeof(string));
            
            return _tbl;
        }
        private void Grid_Clear()
        {
            dt_Cust.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = dt_Cust;
        }

        private void Form_Clear()
        {
            txt_Seq.Text = "";
            dtm_Iss_Date.Text = "";
            pop_Cust.Text = "";
            txt_Cop_Name.Text = "";
            txt_Cop_Pic.Text = "";
            txt_Cop_Use.Text = "";
            txt_Amount.Text = "";
            cbo_category.Text = "";
            cbo_category.Properties.Items.Clear();
            cbo_division.Text = "";
            cbo_division.Properties.Items.Clear();
            txt_card_number.Text="";
            mem_Use_Reason.Text = "";
        }
        private void Form_Clear1()
        {
            SqlDataReader dr_User;
            string UserName = "";
            Boolean bCheck = false;

            //=====
            UserName = Common.comVarUser_K_Name;
            dtm_Iss_Date.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);

            txt_Seq.Text = "";
            pop_Cust.Text = "";
            txt_Cop_Name.Text = "";
            txt_Cop_Pic.Text = "";
            txt_Cop_Use.Text = "";
            txt_Amount.Text = "";
            cbo_category.Text = "";
            cbo_category.Properties.Items.Clear();
            cbo_division.Text = "";
            cbo_division.Properties.Items.Clear();
            txt_card_number.Text = "";
            mem_Use_Reason.Text = "";

            dr_User = f_sl_cop_card_list.get_User(UserName);
            if (dr_User.HasRows) //내꺼 있어.
            {
                bCheck = true;
            }

            dr_1 = f_sl_cop_card_list.get_Category();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    cbo_category.Properties.Items.Add(dr_1["category"].ToString().Trim());
                }
            }
            dr_1.Close();

            if (bCheck == true)
            {
                cbo_category.SelectedText = "개인";
                cbo_category.Text = "개인";
            }
            else
            {
                cbo_category.Properties.Items.Remove("개인");
            }
        }
        
        private void frmCop_Card_Input_Load(object sender, EventArgs e)
        {
            //SqlDataReader dr_1, dr_User;
            //string UserName = "";
            //Boolean bCheck = false;
            Form_Clear1();
            ////=====
            //UserName = Common.comVarUser_K_Name;
            //dtm_Iss_Date.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);
            dtm_Date1.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + "01";
            dtm_Date2.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);


            //dr_User = f_sl_cop_card_list.get_User(UserName);
            //if (dr_User.HasRows) //내꺼 있어.
            //{
            //    bCheck = true;
            //}

            //dr_1 = f_sl_cop_card_list.get_Category();
            //if (dr_1.HasRows)
            //{
            //    while (dr_1.Read())
            //    {
            //        cbo_category.Properties.Items.Add(dr_1["category"].ToString().Trim());
            //    }
            //}
            //dr_1.Close();

            //if (bCheck == true)
            //{
            //    cbo_category.SelectedText = "개인";
            //    cbo_category.Text = "개인";
            //}
            //else
            //{
            //    cbo_category.Properties.Items.Remove("개인");
            //}
            
            Application.DoEvents();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            string sDate1 = "", sDate2 = "", sCard_Number="";
            int iRowHandle = 0;

            sDate1 = dtm_Date1.Text.Trim().Replace("-", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "");

            //=====
            if (sDate1 == "" || sDate2 == "")
            {
                XtraMessageBox.Show("조회에 필요한 필수 항목에 Date 가 누락 되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
            }
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();
            
            //=====
            dr_1 = f_sl_cop.get_Cop_Card(sDate1, sDate2);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
                    
                    grd_List_View.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "iss_date", Common.convert_8_DateTime(dr_1["iss_date"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "card_category", dr_1["card_category"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "card_division", dr_1["card_division"].ToString().Trim());
                    sCard_Number = dr_1["card_number"].ToString().Trim();
                    grd_List_View.SetRowCellValue(iRowHandle, "card_number", sCard_Number.Substring(0,4)+"-"+sCard_Number.Substring(4,4)+"-"+sCard_Number.Substring(8,4)+"-"+sCard_Number.Substring(12,4));
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_id", dr_1["cust_id"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_name", dr_1["cop_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_pic", dr_1["cop_pic"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_use", dr_1["cop_use"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "amount", string.Format("{0:#,##0}", double.Parse(dr_1["amount"].ToString().Trim())));
                    grd_List_View.SetRowCellValue(iRowHandle, "use_reason", dr_1["use_reason"].ToString().Trim());

                }
            }
            dr_1.Close();
            grd_List_View.AddNewRow();
            grd_List_View.MoveFirst();
            grd_List_View_Click(null, null);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            int iRowHandle;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            //Form_Clear();

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            if (grd_List_View.DataRowCount > 0)
            {
                txt_Seq.Text = grd_List_View.GetRowCellValue(iRowHandle, "seq").ToString().Trim();
                dtm_Iss_Date.Text = grd_List_View.GetRowCellValue(iRowHandle, "iss_date").ToString().Trim();
                pop_Cust.Text = grd_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString().Trim();
                txt_Cop_Name.Text = grd_List_View.GetRowCellValue(iRowHandle, "cop_name").ToString().Trim();
                txt_Cop_Pic.Text = grd_List_View.GetRowCellValue(iRowHandle, "cop_pic").ToString().Trim();
                txt_Cop_Use.Text = grd_List_View.GetRowCellValue(iRowHandle, "cop_use").ToString().Trim();
                txt_Amount.Text = grd_List_View.GetRowCellValue(iRowHandle, "amount").ToString().Trim();
                cbo_category.Text = grd_List_View.GetRowCellValue(iRowHandle, "card_category").ToString().Trim();
                cbo_division.Text = grd_List_View.GetRowCellValue(iRowHandle, "card_division").ToString().Trim();
                txt_card_number.Text = grd_List_View.GetRowCellValue(iRowHandle, "card_number").ToString().Trim();
                mem_Use_Reason.Text = grd_List_View.GetRowCellValue(iRowHandle, "use_reason").ToString().Trim();
            }

            if (txt_Seq.Text.Trim() == "")
            {
                dtm_Iss_Date.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);
            }
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            string sSeq = "", sDate1 = "", sCust_Id = "", sCop_Name = "", sCop_Pic = "", sCop_Use = "", sAmount = "", sUse_Reason = "";
            string sCategory = "", sDivision = "", sCard_Number = "";
            string sResult = "";

            sSeq = txt_Seq.Text.Trim();
            sDate1 = dtm_Iss_Date.Text.Trim().Replace("-", "").Replace("_", "") ;
            sCust_Id = pop_Cust.Text.Trim();
            sCop_Name =txt_Cop_Name.Text.Trim();
            sCop_Pic=txt_Cop_Pic.Text.Trim();
            sCop_Use=txt_Cop_Use.Text.Trim();
            sAmount=txt_Amount.Text.Trim();
            sCategory = cbo_category.Text.Trim();
            sDivision = cbo_division.Text.Trim();
            sCard_Number = txt_card_number.Text.Trim().Replace("-","");
            sUse_Reason=mem_Use_Reason.Text.Trim();

            //=====
            if (sDate1 == "" )
            {
                XtraMessageBox.Show("등록에 필요한 필수 항목에 Data 가 누락 되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Iss_Date.Focus();
                return;
            }

            //=====
            if (sCust_Id == "" || sCop_Name == "")
            {
                XtraMessageBox.Show("업체명이 누락되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_Cust.Focus();
                return;
            }

            //=====
            if (sCop_Use == "")
            {
                XtraMessageBox.Show("사용처가 누락되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Cop_Use.Focus();
                return;
            }

            //=====
            if (sAmount == "" )
            {
                XtraMessageBox.Show("사용금액이 누락되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Amount.Focus();
                return;
            }

            //=====
            if (sCard_Number == "" )
            {
                XtraMessageBox.Show("카드 번호가 누락되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_card_number.Focus();
                return;
            }

            //=====
            if (sCop_Pic == "")
            {
                XtraMessageBox.Show("담당자가 누락되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_Cop_Pic.Focus();
                return;
            }

            if (sSeq == "") //======= Save
            {
                DialogResult sYesNo = XtraMessageBox.Show("저장하시겠습니까...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel") return;
                else
                {
                    sSeq = f_sl_cop.get_Max_Seq();
                    if (sSeq == "") sSeq = "1";
                    else sSeq = (Convert.ToInt32(sSeq) + 1).ToString().Trim();
                    sResult = f_sl_cop.save_Cop_Card(sSeq, sDate1, sCust_Id, sCop_Name, sCop_Pic, sCop_Use, sAmount, sCategory, sDivision, sCard_Number, sUse_Reason);
                }

                XtraMessageBox.Show("저장되었습니다...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else //======= Update
            {
                DialogResult sYesNo = XtraMessageBox.Show("수정하시겠습니까...?   ", "[ Up-date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel") return;
                else
                {
                    sResult = f_sl_cop.update_Cop_Card(sSeq, sDate1, sCust_Id, sCop_Name, sCop_Pic, sCop_Use, sAmount, sCategory, sDivision, sCard_Number, sUse_Reason);
                }
                XtraMessageBox.Show("수정되었습니다...!   ", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }


            Cursor.Current = Cursors.Default; Application.DoEvents();
            grd_List_View.FocusedRowHandle = 0;
            cmd_Search_Click(null, null);
            Form_Clear1();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            string sSeq = "", sResult = "";
            
            sSeq = txt_Seq.Text.Trim();

            if (sSeq == "")
            {
                XtraMessageBox.Show("삭제할 Data가 없습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Iss_Date.Focus();
                //Form_Clear();
                return;
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel") return;
                else
                {
                    sResult = f_sl_cop.delete_Cop_Card(sSeq);
                }
            }
            grd_List_View.FocusedRowHandle = 0;
            Form_Clear();
            cmd_Search_Click(null, null);
            frmCop_Card_Input_Load(null, null);
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void pop_Cust_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            dt_Cust = f_co_customer.get_Customer();

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_Cust;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

        }

        private void pop_Cust_Enter(object sender, EventArgs e)
        {
            pop_Cust.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Cust.Text == "")
                {
                    pop_Cust.Text = "";
                    txt_Cop_Name.Text = "";
                    pop_Cust.Focus();
                    return;
                }

                if (pop_Cust.Text.Trim().ToUpper() == "TEMPSHIP")
                {
                    txt_Cop_Name.Properties.ReadOnly = false;
                }
                else
                {
                    DataTable dt_1 = f_co_customer.get_Customer(pop_Cust.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        if (dt_1.Rows[0]["STOP_CUST"].ToString().Trim() == "Y")
                        {
                            XtraMessageBox.Show("This customer is stop code ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            pop_Cust.Text = "";
                            dt_1.Dispose();
                            return;
                        }

                        txt_Cop_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString().Trim();
                    }
                    else
                    {
                        XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        txt_Cop_Name.Text = "";
                        pop_Cust.Text = "";
                        pop_Cust.Focus();
                    }
                    dt_1.Dispose(); 
                }
            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            string sTitle = "";
            sTitle = lbl_Title.Text.Trim();


            if (e.KeyCode == Keys.Enter)
            {
                if (sTitle == "[ CUSTOMER CODE ]")
                {
                    search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim());
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_Cust.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");
            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_Help1.DataSource = dt_Imsi;
            }
            else
            {
                XtraMessageBox.Show("Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                Grid_Clear(); Application.DoEvents();
                dt_Cust = f_co_customer.get_Customer();
            }
        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;
            string sName = null;
            string sTitle = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();
                sName = grd_Help1_View.GetRowCellValue(rowHandle, col_Name1).ToString().Trim();
            }

            //=====
            sTitle = lbl_Title.Text.Trim();
            if (sTitle == "[ CUSTOMER CODE ]")
            {
                pop_Cust.Text = sCode;
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            pop_Cust.ClosePopup();
            dt_Cust.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);

            }
        }

        private void txt_Cop_Name_Click(object sender, EventArgs e)
        {
            if (pop_Cust.Text.Trim().ToUpper() == "TEMPSHIP")
            {
                txt_Cop_Name.Properties.ReadOnly = false;
            }
        }

        private void txt_Cop_Name_Leave(object sender, EventArgs e)
        {
            txt_Cop_Name.Properties.ReadOnly = true;
            txt_Cop_Name.Properties.Appearance.BackColor = Color.FromArgb(224, 224, 224);
        }
        private void cbo_category_SelectedValueChanged(object sender, EventArgs e)
        {
            SqlDataReader dr_1;
            string sCategory = "", UserName = "";
            sCategory = cbo_category.Text.Trim();

            cbo_division.Properties.Items.Clear();
            cbo_division.SelectedItem = null;
            txt_card_number.Text = "";
            UserName = Common.comVarUser_K_Name;

            if (sCategory != "")
            {
                if (sCategory != "개인")
                {
                    dr_1 = f_sl_cop_card_list.get_Division(sCategory,"");

                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {

                            cbo_division.Properties.Items.Add(dr_1["division"].ToString().Trim());
                        }
                    }
                    dr_1.Close();
                }
                else
                {
                    UserName = Common.comVarUser_K_Name;
                    cbo_division.Properties.Items.Add(UserName);
                }
            }

            if (cbo_division.Properties.Items.Count == 1)
            {
                cbo_division.SelectedIndex=0;
            }
            cbo_division.SelectedIndex = 0;
        }


        private void cbo_division_SelectedValueChanged(object sender, EventArgs e)
        {
            SqlDataReader dr_1;
            string sCategory = "", sDivision = "", sCard_Number = "";
            sCategory = cbo_category.Text.Trim();
            sDivision = cbo_division.Text.Trim();

            if (sCategory != "" && sDivision != "")
            {
                dr_1 = f_sl_cop_card_list.get_Card_Number(sCategory, sDivision, "ASC");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        sCard_Number = dr_1["card_number"].ToString().Trim();
                        txt_card_number.Text = sCard_Number.Substring(0,4)+"-"+sCard_Number.Substring(4,4)+"-"+sCard_Number.Substring(8,4)+"-"+sCard_Number.Substring(12,4);
                    }
                }
                dr_1.Close();
            }
            else
            {
                txt_card_number.Text = "";
            }

        }

        private void pop_Cust_MouseLeave(object sender, EventArgs e)
        {

        }

        private void pop_Cust_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust.Text == "")
            {
                pop_Cust.Text = "";
                txt_Cop_Name.Text = "";
                pop_Cust.Focus();
                return;
            }

            if (pop_Cust.Text.Trim().ToUpper() == "TEMPSHIP")
            {
                txt_Cop_Name.Properties.ReadOnly = false;
            }
            else
            {
                DataTable dt_1 = f_co_customer.get_Customer(pop_Cust.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    if (dt_1.Rows[0]["STOP_CUST"].ToString().Trim() == "Y")
                    {
                        XtraMessageBox.Show("This customer is stop code ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_Cust.Text = "";
                        dt_1.Dispose();
                        return;
                    }

                    txt_Cop_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString().Trim();
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Cop_Name.Text = "";
                    pop_Cust.Text = "";
                    pop_Cust.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void dtm_Iss_Date_EditValueChanged(object sender, EventArgs e)
        {
            //string sToday, sIss_Date, sToday_Month, sIss_Date_Month;

            //sToday = Common.GetSystemDate();
            //sIss_Date = dtm_Iss_Date.Text.Trim().Replace("-", "").Replace("_", "");
            //sToday_Month = sToday.Substring(4, 2);
            //if (sIss_Date != "") sIss_Date_Month = sIss_Date.Substring(4, 2);
            //else sIss_Date_Month = "0";

            //if (int.Parse(sToday_Month) > int.Parse(sIss_Date_Month))
            //{
            //    if (int.Parse(sToday.Substring(6, 2)) > 15)
            //    {
            //        cmd_Save.Enabled = false;
            //        cmd_Delete.Enabled = false;
            //    }
            //    else
            //    {
            //        cmd_Save.Enabled = true;
            //        cmd_Delete.Enabled = true;
            //    }
            //}
            //else
            //{
            //    cmd_Save.Enabled = false;
            //    cmd_Delete.Enabled = false;
            //}


        }

        private void dtm_Iss_Date_Leave(object sender, EventArgs e)
        {
            string sToday;
            int iDiff_Month;
            DateTime dToday, dIss_Date;
            
            
            sToday = Common.GetSystemDate();
            dToday = DateTime.Parse(Common.convert_8_DateTime(sToday));
            dIss_Date = DateTime.Parse(dtm_Iss_Date.Text.Trim());
            iDiff_Month = (12 * (dToday.Year - dIss_Date.Year))+ (dToday.Month - dIss_Date.Month);
            
            //=====
            if (dToday > dIss_Date)
            {
                if(iDiff_Month == 0)
                {
                    cmd_Save.Enabled = true;
                    cmd_Delete.Enabled = true;
                }
                else if (iDiff_Month > 1)
                {
                    cmd_Save.Enabled = false;
                    cmd_Delete.Enabled = false;
                }
                else
                {
                    if (int.Parse(dToday.Day.ToString()) > 15)
                    {
                        cmd_Save.Enabled = false;
                        cmd_Delete.Enabled = false;
                    }
                    else
                    {
                        cmd_Save.Enabled = true;
                        cmd_Delete.Enabled = true;
                    }
                }
            }
            else if (dToday < dIss_Date)//=== 선택한 날짜가 현재 날짜보다 이후일때
            {
                cmd_Save.Enabled = false;
                cmd_Delete.Enabled = false;
            }

            else //===선택한 날짜가 현재 날짜가 같을때
            {
                cmd_Save.Enabled = true;
                cmd_Delete.Enabled = true;
            }
        }

        private void cmd_Clear_Click(object sender, EventArgs e)
        {
            grd_List.DataSource = null;
            Form_Clear1();
        }
       
    }
}