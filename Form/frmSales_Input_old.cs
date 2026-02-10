using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraEditors.Controls;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmSales_Input_old : DevExpress.XtraEditors.XtraForm
    {
        //=====
        public static string sDBO_Set = "";
        
        //===== Multi Window
        frmQuotation_Input _frmQuotation_Input = null;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Per = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;

        public frmSales_Input_old()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable();

            grd_Per.DataSource = CreateTable_Per();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("sales_no", typeof(string));
            _tbl.Columns.Add("s_method", typeof(string));
            _tbl.Columns.Add("type", typeof(string));
            _tbl.Columns.Add("sales_type", typeof(string));
            _tbl.Columns.Add("sales_area", typeof(string));
            _tbl.Columns.Add("volume", typeof(string));
            _tbl.Columns.Add("n_revenue", typeof(string));
            _tbl.Columns.Add("process", typeof(string));
            _tbl.Columns.Add("quotation", typeof(string));
            _tbl.Columns.Add("quotation_date", typeof(string));
            _tbl.Columns.Add("transition", typeof(string));
            _tbl.Columns.Add("need", typeof(string));
            _tbl.Columns.Add("fail", typeof(string));
            _tbl.Columns.Add("finish", typeof(string));
            _tbl.Columns.Add("sales_date", typeof(string));
            _tbl.Columns.Add("sop", typeof(string));
            _tbl.Columns.Add("remark", typeof(string));

            return _tbl;
        }

        private DataTable CreateTable_Per()
        {
            //=====
            _tbl_Per.Columns.Add("yyyymm", typeof(string));
            _tbl_Per.Columns.Add("si", typeof(string));
            _tbl_Per.Columns.Add("so", typeof(string));
            _tbl_Per.Columns.Add("ai", typeof(string));
            _tbl_Per.Columns.Add("ao", typeof(string));
            _tbl_Per.Columns.Add("profit", typeof(string));
            
            return _tbl_Per;
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (chk_Temp.Checked == false)
            {
                if (cbo_Gubun_DBO.Text.Trim() == "KOR") 
                {
                    //dt_1 = f_co_customer.get_Customer_Multi(" 'S', 'C', 'N', 'P', 'M', 'F' ");
                    dt_1 = f_co_customer.get_Customer();                    
                }
                else
                {
                    dt_1 = f_co_customer.get_Customer_Multi_Foreign(" 'S', 'C', 'N', 'P', 'M', 'F' ", sDBO_Set);
                }
                
                grd_Help1_View.Columns[0].FieldName = "cust_id";
                grd_Help1_View.Columns[1].FieldName = "cust_kname";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ CUSTOMER CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_om_sales.get_Sales_1(sDBO_Set);
                grd_Help1_View.Columns[0].FieldName = "cust_id";
                grd_Help1_View.Columns[1].FieldName = "cust_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ TEMPORARY CUSTOMER CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Item_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_item.get_Item();
            grd_Help1_View.Columns[0].FieldName = "item_id";
            grd_Help1_View.Columns[1].FieldName = "item_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ ITEM CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmSales_Input_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1260, 735);
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Item_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Item.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                return;
            }

            //=====
            if (chk_Temp.Checked == false)
            {
                //===== 일반 Code 가져 올 경우
                if (cbo_Gubun_DBO.Text.Trim() == "KOR")
                {
                    dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                }
                else
                {
                    dt_1 = f_co_customer.get_Customer_Foreign(pop_Cust_ID.Text.Trim(), sDBO_Set);
                }
                
                if (dt_1.Rows.Count > 0)
                {
                    //=====
                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Cust_ID.Text = "";
                    txt_Cust_Name.Text = "";
                }
                dt_1.Dispose();
            }
            else
            {
                //===== Temporary Code 가져 올 경우
                dr_1 = f_om_sales.get_Sales(pop_Cust_ID.Text.Trim(), sDBO_Set);
                if (dr_1.HasRows)
                {
                    //=====
                    dr_1.Read();
                    txt_Cust_Name.Text = dr_1["CUST_NAME"].ToString();
                }
                else
                {
                    XtraMessageBox.Show("Temporary Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_Cust_ID.Text = "";
                    txt_Cust_Name.Text = "";
                }
                dr_1.Close();
            }
        }

        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_Sales.Text.Trim() == "")
            {
                txt_FM_Sales_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_Sales.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_Sales_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_FM_Sales_Name.Text = "";
            }
            dt_1.Dispose();  
        }

        private void pop_Item_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Item.Text == "")
            {
                txt_Item_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_item.get_Item(pop_Item.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Item_Name.Text = dt_1.Rows[0]["ITEM_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Item Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Item.Text = "";
                txt_Item_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ TEMPORARY CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CHANGE CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }

                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            //=====
            switch (sArg_Flag)
            {
                case "TWO":
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " + sArg_SQL_Text_2 + " '%" + sArg_Key + "%'");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " + sArg_SQL_Text_2 + " '%" + sArg_Key + "%'" +
                                           " OR " + sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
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
                case "[ CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ TEMPORARY CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                case "[ ITEM CODE ]": { pop_Item.Text = sCode; break; }
                case "[ CHANGE CUSTOMER CODE ]": { pop_CH_Code.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_FM_Sales.ClosePopup();
            pop_Item.ClosePopup();
            pop_CH_Code.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "", sMeeting_Date = "", sTemp_Str = "", sTemp_Code = "", sInfo_Check="";

            if (cbo_Gubun_DBO.Text.Trim() == "IND" || cbo_Gubun_DBO.Text.Trim() == "VNM")
            {
                XtraMessageBox.Show("IND or VNM View is Only Possible...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Sales Data Closed.    not Save...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Focus();
                return;
            }

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("고객 Code Data 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Focus();
                return;
            }

            if (txt_Cust_PIC.Text.Trim() == "")
            {
                XtraMessageBox.Show("고객 기초 정보가 없습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Cust_PIC.Focus();
                return;
            }

            if (txt_Item_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Item Data 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Item.Focus();
                return;
            }

            if (txt_FM_Sales_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Sales Man Data 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Focus();
                return;
            }

            if (grd_View.DataRowCount == 0)
            {
                XtraMessageBox.Show("1개 이상의 Business Opportunity 가 존재해야 합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Focus();
                return;
            }

            //=====
            if (chk_Temp.Checked == true)
                sTemp_Code = "Y";
            else
                sTemp_Code = "N";

            if (chk_Secu_Sales.Checked == true)
                sInfo_Check = "Y";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //===== Save
            dr_1 = f_om_sales.get_Sales(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                if (dr_1["INFO_CHECK"].ToString().Trim() == "Y")
                {
                    if (Common.comVarUser_Info_Check != "Y")
                    {
                        if (Common.comVarUserID != dr_1["W_ID"].ToString().Trim())
                        {
                            XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            Cursor.Current = Cursors.Default;
                            return;
                        }
                    }
                }

                //===== Update
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sResult = f_om_sales.update_Sales(pop_Cust_ID.Text.Trim(), txt_Cust_Name.Text.Trim(), sTemp_Code, sInfo_Check, txt_Cust_PIC.Text.Trim(),
                                                  pop_Item.Text.Trim(),    txt_Item_Name.Text.Trim(), pop_FM_Sales.Text.Trim(), txt_FM_Sales_Name.Text.Trim());

                if (sResult == "UPDATE" && grd_View.DataRowCount > 0)
                {
                    //=====
                    sales_Detail_Save();
                }

                sMeeting_Date = dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", "");
                if (sResult == "UPDATE" && sMeeting_Date != "" && mom_Meet_Contents.Text.Trim() != "")
                {
                    //===== Meeting Data 수정
                    dr_1 = f_om_sales_meeting.get_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sDBO_Set);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_meeting.update_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str, Common.comVarUserID, sInfo_Check);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_meeting.save_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str, Common.comVarUserID, sInfo_Check);
                    }
                    dr_1.Close();
                }

                if (mom_Contents_Auto_Input.Text != "")  //===== Partner Detail
                {
                    dr_1 = f_om_sales_ptn_detail.get_Sales_PTN_Detail(pop_Cust_ID.Text.Trim(), sDBO_Set);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Contents_Auto_Input.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_ptn_detail.update_PTN_Detail(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Contents_Auto_Input.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_ptn_detail.save_Sales_PTN_Detail(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                }
            }
            else
            {
                //===== Insert
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ New Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //===== Sales Main 입력
                sResult = f_om_sales.save_Sales(pop_Cust_ID.Text.Trim(), txt_Cust_Name.Text.Trim(), sTemp_Code, sInfo_Check, txt_Cust_PIC.Text.Trim(),
                                                pop_Item.Text.Trim(),    txt_Item_Name.Text.Trim(), pop_FM_Sales.Text.Trim(), txt_FM_Sales_Name.Text.Trim());

                if (sResult == "SAVE" && grd_View.DataRowCount > 0)
                {
                    //=====
                    sales_Detail_Save();
                }

                sMeeting_Date = dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", "");
                if (sResult == "SAVE" && sMeeting_Date != "" && mom_Meet_Contents.Text.Trim() != "")
                {
                    //===== Meeting Data 입력 저장
                    dr_1 = f_om_sales_meeting.get_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sDBO_Set);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_meeting.update_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str, pop_FM_Sales.Text.Trim(), sInfo_Check);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Meet_Contents.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_meeting.save_Sales_Meeting(pop_Cust_ID.Text.Trim(), sMeeting_Date, sTemp_Str, pop_FM_Sales.Text.Trim(), sInfo_Check);
                    }
                    dr_1.Close();
                }

                if (mom_Contents_Auto_Input.Text != "")  //===== Partner Detail
                {
                    dr_1 = f_om_sales_ptn_detail.get_Sales_PTN_Detail(pop_Cust_ID.Text.Trim(), sDBO_Set);
                    if (dr_1.HasRows)
                    {
                        //===== Update
                        sTemp_Str = mom_Contents_Auto_Input.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_ptn_detail.update_PTN_Detail(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                    else
                    {
                        //===== Insert
                        sTemp_Str = mom_Contents_Auto_Input.Text.Trim().Replace("'", "`");
                        sResult = f_om_sales_ptn_detail.save_Sales_PTN_Detail(pop_Cust_ID.Text.Trim(), sTemp_Str);
                    }
                }
            }
            Application.DoEvents();

            //===== 관련 Sales Man 저장하기
            fun_Save_Related_SalesMan(pop_Cust_ID.Text.Trim(), sMeeting_Date);

            //=====
            Cursor.Current = Cursors.Default;

            //=====
            cmd_Search_Click(null, null);
        }

        private void fun_Save_Related_SalesMan(string sArg_Cust_ID, string sArg_Meeting_Date)
        {
            //=====
            int iPos;
            string sRelated_SalesMan, sRelated_SalesMan_List = "", sResult;

            //=====
            foreach (CheckedListBoxItem Item in chklst_SalesMan_List.Items)
            {
                if (Item.CheckState == CheckState.Checked)
                {
                    iPos = Item.ToString().Trim().IndexOf("(");
                    sRelated_SalesMan = Item.ToString().Substring(0, iPos).Trim();

                    if (sRelated_SalesMan_List == "")
                        sRelated_SalesMan_List = sRelated_SalesMan;
                    else
                        sRelated_SalesMan_List = sRelated_SalesMan_List + " " + sRelated_SalesMan;
                }
            }

            if (sRelated_SalesMan_List == "") return;
            
            //===== Update
            sResult = f_om_sales_meeting.update_Sales_Meeting(pop_Cust_ID.Text.Trim(), sArg_Meeting_Date, sRelated_SalesMan_List);

        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sWriteBy_ID = "";

            //=====
            if (pop_Cust_ID.Text.Trim() == "")
            {
                pop_Cust_ID.Focus();
                return;
            }

            if (cbo_Gubun_DBO.Text.Trim() == "KOR") sDBO_Set = "";
            if (cbo_Gubun_DBO.Text.Trim() == "IND") sDBO_Set = "FLOGIS_IND.DBO.";
            if (cbo_Gubun_DBO.Text.Trim() == "VNM") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (cbo_Gubun_DBO.Text.Trim() == "CHN") sDBO_Set = "FLOGIS_CHN.DBO.";

            //=====
            formClear();
            Application.DoEvents();

            //=====
            Cursor.Current = Cursors.WaitCursor;

            dr_1 = f_om_sales.get_Sales(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();

                if (dr_1["INFO_CHECK"].ToString().Trim() == "Y")
                {
                    if (Common.comVarUser_Info_Check != "Y")
                    {
                        if (Common.comVarUserID != dr_1["W_ID"].ToString().Trim())
                        {
                            XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            Cursor.Current = Cursors.Default;
                            return;
                        }
                    }
                }
                
                //=====
                if (dr_1["TEMP_CODE"].ToString() == "Y")
                    chk_Temp.Checked = true;
                else
                    chk_Temp.Checked = false;

                txt_Cust_PIC.Text = dr_1["CUST_PIC"].ToString().Trim();
                pop_Item.Text = dr_1["ITEM_ID"].ToString().Trim();
                txt_Item_Name.Text = dr_1["ITEM_NAME"].ToString().Trim();
                pop_FM_Sales.Text = dr_1["SALES_ID"].ToString().Trim();
                txt_FM_Sales_Name.Text = dr_1["SALES_NAME"].ToString().Trim();
                txt_WriteDate.Text = Common.convert_8_DateTime(dr_1["SALES_DT"].ToString().Trim());

                sWriteBy_ID = dr_1["W_ID"].ToString().Trim();

                if (dr_1["INFO_CHECK"].ToString().Trim() == "Y")
                {
                    chk_Secu_Sales.Checked = true;
                }

                if (dr_1["INTER_CUSTOMER"].ToString().Trim() == "Y")
                    chk_BookMark.Checked = true;
                else
                    chk_BookMark.Checked = false;

                //===== Sales Detail
                display_Shipment_Detail();

                grd_View.RefreshData();
                Application.DoEvents();

                //===== 관련 SalesMan 보여주기
                if (pop_Cust_ID.Text.Trim() != "") display_Related_Sales(pop_Cust_ID.Text.Trim());

                //===== Meeting data 검색
                display_Sales_Meeting();

                //===== Partner Detail data 검색
                //display_Sales_PTN_Detail();

                //===== 영업 Process 보여주기 고객 기준으로
                display_Sales_Process();

                //===== 고객 실적 보여주기
                display_Cust_Performance();
            }
            else
            {
                //=====
                //rad_Lock.Checked = false; rad_Unlock.Checked = true;

                XtraMessageBox.Show("New Data... Would you like to add the information...?   ", "[ New ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            dr_1.Close();

            //===== Write By
            if (sWriteBy_ID != "")
            {
                DataTable dt_Imsi = new DataTable();

                dt_Imsi = f_co_user.Get_USER_Connect_Stop_User(sWriteBy_ID);

                txt_WriteBy.Text = sWriteBy_ID;
                txt_WriteBy_Name.Text = dt_Imsi.Rows[0]["USER_KNAME"].ToString();

                dt_Imsi.Dispose();
            }

            //=====
            grd_View.RefreshData();
            grd_View.FocusedRowHandle = 0;
            txt_Cust_PIC.Focus();

            Cursor.Current = Cursors.Default;
        }

        private void display_Shipment_Detail()
        {
            //=====
            int iRowHandle;
            string sSales_No, sShip_Type = "", sSales_Type = "", sNet_Reve = "", sTotal_Reve = "0";
            string sResult;
            string chkSOP = null;

            //=====
            dr_2 = f_om_sales_detail.get_Sales_Detail(pop_Cust_ID.Text.Trim(), "SORT", "", sDBO_Set);
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    //=====
                    sShip_Type = dr_2["SHIP_TYPE"].ToString().Trim();
                    if (sShip_Type == "OE") sShip_Type = "Ocean Export";
                    if (sShip_Type == "OI") sShip_Type = "Ocean Import";
                    if (sShip_Type == "AE") sShip_Type = "Air Export";
                    if (sShip_Type == "AI") sShip_Type = "Air Import";
                    if (sShip_Type == "TT") sShip_Type = "Triangle";
                    if (sShip_Type == "NN") sShip_Type = "NONE";

                    sSales_Type = dr_2["SALES_TYPE"].ToString().Trim();
                    if (sSales_Type == "O") sSales_Type = "NOMI";
                    if (sSales_Type == "S") sSales_Type = "SALES";
                    if (sSales_Type == "F") sSales_Type = "FREE";
                    if (sSales_Type == "L") sSales_Type = "LEAD";
                    if (sSales_Type == "N") sSales_Type = "NONE";

                    grd_View.AddNewRow();
                    iRowHandle = grd_View.GetRowHandle(grd_View.DataRowCount);

                    sSales_No = dr_2["SALES_NO"].ToString().Trim();
                    grd_View.SetRowCellValue(iRowHandle, "sales_no", sSales_No);
                    grd_View.SetRowCellValue(iRowHandle, "s_method", sShip_Type);
                    grd_View.SetRowCellValue(iRowHandle, "type", dr_2["SHIP_GUBUN"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "sales_type", sSales_Type);
                    grd_View.SetRowCellValue(iRowHandle, "sales_area", dr_2["SALES_AREA"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "volume", dr_2["VOLUME"].ToString().Trim());

                    sNet_Reve = dr_2["NET_REVENUE"].ToString().Trim();
                    if(sNet_Reve != "") sTotal_Reve = (Int32.Parse(sTotal_Reve) + Int32.Parse(sNet_Reve)).ToString();
                    grd_View.SetRowCellValue(iRowHandle, "n_revenue", sNet_Reve);

                    sResult = get_BIZ_Process_Status(pop_Cust_ID.Text.Trim(), sSales_No);
                    grd_View.SetRowCellValue(iRowHandle, "process", sResult);

                    grd_View.SetRowCellValue(iRowHandle, "quotation", dr_2["QUOTATION"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "quotation_date", dr_2["QUOTATION_DATE"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "transition", dr_2["TRANSITION"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "need", dr_2["NEED"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "finish", dr_2["FINISH"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "fail", dr_2["FAIL"].ToString().Trim());
                    grd_View.SetRowCellValue(iRowHandle, "sales_date", Common.convert_8_DateTime(dr_2["SALES_DT"].ToString().Trim()));
                    grd_View.SetRowCellValue(iRowHandle, "remark", dr_2["REMARK"].ToString().Trim());

                    chkSOP = f_om_sales_sop.check_Data_2(sSales_No, sDBO_Set);
                    if (chkSOP == "Y")
                    {
                        grd_View.SetRowCellValue(iRowHandle, "sop", "Y");
                    }
                    else
                    {
                        grd_View.SetRowCellValue(iRowHandle, "sop", "");
                    }
                }
            }
            txt_Total_Reve.Text = string.Format("{0:#,##0}", double.Parse(sTotal_Reve));
            dr_2.Close();

            ////===== 빈 Row 만들기
            grd_View.AddNewRow();
        }

        public static string get_BIZ_Process_Status(string sArg_Cust_ID, string sArg_Sales_No)
        {
            //=====
            string sReturn_Result = "", sImsi = "";

            //=====
            sImsi = get_Process_Search(sArg_Cust_ID, sDBO_Set);
            if (sImsi == "OK")
            {
                sReturn_Result = "Search";

                sImsi = get_Process_Contact(sArg_Cust_ID, sDBO_Set);
                if (sImsi == "OK")
                {
                    sReturn_Result = "Contact";

                    sImsi = get_Process_Quo_Need_Tran_Finish(sArg_Cust_ID, sArg_Sales_No);
                    if (sImsi != "NOT")
                    {
                        sReturn_Result = sImsi;

                        if (sReturn_Result != "Fail" && sReturn_Result != "Finish")
                        {
                            sImsi = get_Process_Arrange_Repeat(sArg_Sales_No, sDBO_Set);
                            if (Int32.Parse(sImsi) > 0)
                            {
                                if (Int32.Parse(sImsi) == 1) sReturn_Result = "Arrange";
                                if (Int32.Parse(sImsi) > 1) sReturn_Result = "Repeat";
                            }
                        }
                    }
                }
            }

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Arrange_Repeat(string sArg_Sales_No, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result = "0";

            //=====
            SqlDataReader dr_3;

            //=====

            if (sArg_DBO_Set == "")
            {
                dr_3 = f_om_booking.get_Booking_SalesNo_Count(sArg_Sales_No, "");
            }
            else
            {
                dr_3 = f_om_booking.get_Booking_SalesNo_Count_Foreign(sArg_Sales_No, "", sArg_DBO_Set);
            }
            
            if (dr_3.HasRows)
            {
                dr_3.Read();

                sReturn_Result = dr_3["CNT"].ToString();
            }

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Search(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;

            //=====
            dr_3 = f_om_sales.get_Sales(sArg_Cust_ID, sArg_DBO_Set);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
                sReturn_Result = "NOT";

            dr_3.Close();

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Search_VNM(string sArg_Cust_ID)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;

            //=====
            dr_3 = f_om_sales.get_Sales_VNM(sArg_Cust_ID);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
                sReturn_Result = "NOT";

            dr_3.Close();

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Contact(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;
            SqlDataReader dr_4;

            //=====
            dr_3 = f_om_sales_meeting.get_Sales_Meeting(sArg_Cust_ID, sArg_DBO_Set);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
            {
                //=====
                dr_4 = f_om_sales_ptn_detail.get_Sales_PTN_Detail(sArg_Cust_ID, sArg_DBO_Set);
                if (dr_4.HasRows)
                    sReturn_Result = "OK";
                else
                    sReturn_Result = "NOT";

                dr_4.Close();
            }
            dr_3.Close();

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Quo_Need_Tran_Finish(string sArg_Cust_ID, string sArg_Sales_No)
        {
            //=====
            string sResult = "NOT";

            //=====
            SqlDataReader dr_4;

            //=====
            dr_4 = f_om_sales_detail.get_Sales_Detail(sArg_Cust_ID, sArg_Sales_No, sDBO_Set);
            if (dr_4.HasRows)
            {
                dr_4.Read();

                if (dr_4["QUOTATION"].ToString() == "Y")
                {
                    sResult = "Quotation";

                    if (dr_4["NEED"].ToString() != "")
                    {
                        sResult = "Need";

                        if (dr_4["TRANSITION"].ToString() == "Y")
                        {
                            sResult = "Transition";

                            if (dr_4["FINISH"].ToString() == "Y")
                            {
                                sResult = "Finish";
                            }
                        }
                    }
                }
                else
                {
                    sResult = "NOT";
                }
                
                if (dr_4["FAIL"].ToString() != "") 
                    sResult = "Fail";
            }
            else
                sResult = "NOT";

            dr_4.Close();

            //=====
            return sResult;
        }

        private void display_Sales_Process()
        {
            //=====
            string sResult;

            //===== 견적제시 lbl_Quo, 고객 Need, Transition, 선적 확정 및 지속 선적
            sResult = get_Check_Process_Item();

            if (sResult.Substring(3, 1) == "Y") //===== 모두 실패 
                return;

            switch (sResult.Substring(0, 1)) //===== Quotation
            {
                case "Y": { lbl_Quo.Appearance.Image = Properties.Resources.blue_ball; break; }
                case "M": { lbl_Quo.Appearance.Image = Properties.Resources.b_r_ball; break; }
                case "N": { lbl_Quo.Appearance.Image = Properties.Resources.red_ball; break; }
            }

            switch (sResult.Substring(1, 1)) //===== Need
            {
                case "Y": { lbl_Need.Appearance.Image = Properties.Resources.blue_ball; break; }
                case "M": { lbl_Need.Appearance.Image = Properties.Resources.b_r_ball; break; }
                case "N": { lbl_Need.Appearance.Image = Properties.Resources.red_ball; break; }
            }

            switch (sResult.Substring(2, 1)) //===== Transition
            {
                case "Y": { lbl_Tran.Appearance.Image = Properties.Resources.blue_ball; break; }
                case "M": { lbl_Tran.Appearance.Image = Properties.Resources.b_r_ball; break; }
                case "N": { lbl_Tran.Appearance.Image = Properties.Resources.red_ball; break; }
            }

            switch (sResult.Substring(4, 1)) //===== Arrange 선적확정
            {
                case "Y": { lbl_Arrange.Appearance.Image = Properties.Resources.blue_ball; break; }
                case "M": { lbl_Arrange.Appearance.Image = Properties.Resources.b_r_ball; break; }
                case "N": { lbl_Arrange.Appearance.Image = Properties.Resources.red_ball; break; }
            }

            switch (sResult.Substring(5, 1)) //===== Repeat 지속선적
            {
                case "Y": { lbl_Repeat.Appearance.Image = Properties.Resources.blue_ball; break; }
                case "M": { lbl_Repeat.Appearance.Image = Properties.Resources.b_r_ball; break; }
                case "N": { lbl_Repeat.Appearance.Image = Properties.Resources.red_ball; break; }
            }
            
            //===== 업체탐색 화주정보 입력 여부
            if (txt_Cust_PIC.Text.Trim() != "" && txt_Item_Name.Text != "" && txt_FM_Sales_Name.Text != "")
                lbl_Search.Appearance.Image = Properties.Resources.blue_ball;
            else
                lbl_Search.Appearance.Image = Properties.Resources.red_ball;

            //===== 컨택 Meeting 을 할 경우
            if (mom_Meet_Contents.Text.Trim() != "" || mom_Contents_Auto_Input.Text.Trim() != "")
                lbl_Contact.Appearance.Image = Properties.Resources.blue_ball;
            else
                lbl_Contact.Appearance.Image = Properties.Resources.red_ball;
        }

        private string get_Check_Process_Item()
        {
            //=====
            int iRowHandle;
            int iGird_Total_Count;
            int iQuo_Y_Count = 0, iNeed_Y_Count = 0, iTran_Y_Count = 0, iFail_Y_Count = 0, iArrange_Y_Count = 0, iRepeat_Y_Count = 0;
            string sSales_No, sImsi;
            string sQuo = "", sQuo_Result = "", sNeed = "", sNeed_Result = "", sTran = "", sFinish = "", sTran_Result = "", sFail = "", sFail_Result = "";
            string sArr_Result = "", sRepeat_Result = "";

            //=====
            iGird_Total_Count = grd_View.DataRowCount - 1;

            if (iGird_Total_Count == 0) return "NNNNNN";

            for (int i = 0; i <= grd_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_View.GetRowHandle(i);
                sSales_No = grd_View.GetRowCellValue(iRowHandle, "sales_no").ToString();
                sQuo = grd_View.GetRowCellValue(iRowHandle, "quotation").ToString();
                sNeed = grd_View.GetRowCellValue(iRowHandle, "need").ToString();
                sTran = grd_View.GetRowCellValue(iRowHandle, "transition").ToString();
                sFinish = grd_View.GetRowCellValue(iRowHandle, "finish").ToString();
                sFail = grd_View.GetRowCellValue(iRowHandle, "fail").ToString();

                if (sSales_No != "")
                {
                    if (sQuo == "Y") iQuo_Y_Count += 1;
                    if (sNeed != "") iNeed_Y_Count += 1;
                    if (sTran == "Y") iTran_Y_Count += 1;
                    if (sFail != "") iFail_Y_Count += 1;

                    sImsi = get_Process_Arrange_Repeat(sSales_No, sDBO_Set);
                    
                    if (Int32.Parse(sImsi) == 1) 
                        iArrange_Y_Count += 1;
                    else
                        if (sFinish == "Y") iArrange_Y_Count += 1;

                    if (Int32.Parse(sImsi) > 1) iRepeat_Y_Count += 1;
                }
            }

            if (iGird_Total_Count == iQuo_Y_Count)
                sQuo_Result = "Y";
            else
            {
                if (iQuo_Y_Count == 0)
                    sQuo_Result = "N";
                else
                    sQuo_Result = "M";
            }

            if (iGird_Total_Count == iNeed_Y_Count)
                sNeed_Result = "Y";
            else
            {
                if (iNeed_Y_Count == 0)
                    sNeed_Result = "N";
                else
                    sNeed_Result = "M";
            }

            if (iGird_Total_Count == iTran_Y_Count)
                sTran_Result = "Y";
            else
            {
                if (iTran_Y_Count == 0)
                    sTran_Result = "N";
                else
                    sTran_Result = "M";
            }

            if (iGird_Total_Count == iFail_Y_Count)
                sFail_Result = "Y";
            else
            {
                if (iFail_Y_Count == 0)
                    sFail_Result = "N";
                else
                    sFail_Result = "M";
            }

            if (iGird_Total_Count == iArrange_Y_Count)
                sArr_Result = "Y";
            else
            {
                if (iArrange_Y_Count == 0)
                    sArr_Result = "N";
                else
                    sArr_Result = "M";
            }

            if (iGird_Total_Count == iRepeat_Y_Count)
            {
                sArr_Result = "Y";
                sRepeat_Result = "Y";
            }
            else
            {
                if (iRepeat_Y_Count == 0)
                    sRepeat_Result = "N";
                else
                    sRepeat_Result = "M";
            }

            //=====
            return sQuo_Result + sNeed_Result + sTran_Result + sFail_Result + sArr_Result + sRepeat_Result;
        }

        private void formClear()
        {
            //=====
            txt_Cust_PIC.Text = "";

            lbl_Search.Appearance.Image = Properties.Resources.red_ball;
            lbl_Contact.Appearance.Image = Properties.Resources.red_ball;
            lbl_Quo.Appearance.Image = Properties.Resources.red_ball;
            lbl_Tran.Appearance.Image = Properties.Resources.red_ball;
            lbl_Need.Appearance.Image = Properties.Resources.red_ball;
            lbl_Arrange.Appearance.Image = Properties.Resources.red_ball;
            lbl_Repeat.Appearance.Image = Properties.Resources.red_ball;

            pop_Item.Text = ""; txt_Item_Name.Text = "";

            txt_Sales_No.Text = ""; cbo_S_Method.Text = ""; cbo_Type.Text = ""; cbo_Sales_Type.Text = ""; txt_S_Area.Text = ""; txt_Volume.Text = ""; txt_N_Revenue.Text = "";
            chk_Quo.Checked = false; dtm_Quo.Text = ""; chk_Tran.Checked = false; chk_Finish.Checked = false; txt_Total_Reve.Text = "";
            mom_Needs.Text = ""; mom_Fail_Reason.Text = "";
            _tbl.Clear();

            dtm_Meeting_DT.Text = ""; mom_Meet_Contents.Text = ""; mom_Needs.Text = ""; lst_M_Date.Items.Clear();
            mom_Contents_Auto_Input.Text = "";

            pop_FM_Sales.Text = Common.comVarUserID; txt_FM_Sales_Name.Text = "";
            chk_Secu_Sales.Checked = false;

            txt_WriteBy.Text = ""; txt_WriteBy_Name.Text = ""; txt_WriteDate.Text = "";

            chk_BookMark.Checked = false;

            _tbl_Per.Clear();

            chklst_SalesMan_List.Items.Clear();
        }

        private void display_Related_Sales(string sCust_ID)
        {
            //=====
            string sUser_ID, sUser_Name;

            //=====
            SqlDataReader dr_1;

            //=====
            dr_1 = f_co_user.Get_USER_2(" '01', '12', '13', '14' ");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sUser_ID = dr_1["USER_ID"].ToString().Trim();
                    sUser_Name = dr_1["USER_KNAME"].ToString().Trim();

                    chklst_SalesMan_List.Items.Add(sUser_ID + " " + "(" + sUser_Name + ")");
                }
            }
            dr_1.Close();
        }

        private void display_Cust_Performance()
        {
            //=====
            int iRowHandle = 0, iChknum = 0;
            string sYYYYMM, sYYYYMM_OLD = "", sShip_Method, sGubun_IO, sCNT, sProfit, sProfit_SUM = "0", sCust_ID, sTemp;
            bool bNumber;

            //=====
            SqlDataReader dr_1;

            //=====
            sCust_ID = pop_Cust_ID.Text.Trim();

            //=====
            if (sCust_ID == "")
            {
                return;
            }
            else
            {
                if (sCust_ID.Substring(0, 1) == "T")                      //===== Temp Code 인지 아닌지 확인
                {
                    sTemp = sCust_ID.Substring(1, 1);
                    bNumber = int.TryParse(sTemp, out iChknum);
                    if (bNumber == true)
                        return;
                }
            }
            
            //=====
            dr_1 = f_v_per_sum.get_v_Per_SUM_Cust_Month_Bound_Count(pop_Cust_ID.Text);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sYYYYMM = dr_1["YYYYMM"].ToString().Trim().Substring(0, 4) + "-" + dr_1["YYYYMM"].ToString().Trim().Substring(4, 2);
                    sShip_Method = dr_1["SHIP_METHOD"].ToString().Trim();
                    sGubun_IO = dr_1["GUBUN_IO"].ToString().Trim();
                    sCNT = dr_1["CNT"].ToString().Trim();
                    sProfit = dr_1["PROFIT"].ToString().Trim();

                    if (sYYYYMM != sYYYYMM_OLD)
                    {
                        grd_Per_View.AddNewRow();
                        iRowHandle = grd_Per_View.GetRowHandle(grd_Per_View.DataRowCount);

                        sProfit_SUM = "0";
                    }

                    grd_Per_View.SetRowCellValue(iRowHandle, "yyyymm", sYYYYMM);

                    if (sShip_Method == "S" && sGubun_IO == "I") grd_Per_View.SetRowCellValue(iRowHandle, "si", sCNT);
                    if (sShip_Method == "S" && sGubun_IO == "O") grd_Per_View.SetRowCellValue(iRowHandle, "so", sCNT);
                    if (sShip_Method == "A" && sGubun_IO == "I") grd_Per_View.SetRowCellValue(iRowHandle, "ai", sCNT);
                    if (sShip_Method == "A" && sGubun_IO == "O") grd_Per_View.SetRowCellValue(iRowHandle, "ao", sCNT);

                    sProfit_SUM = (double.Parse(sProfit_SUM) + double.Parse(sProfit)).ToString();
                    grd_Per_View.SetRowCellValue(iRowHandle, "profit", Common.convert_Number_Format(sProfit_SUM));

                    sYYYYMM_OLD = sYYYYMM;
                }
            }
            dr_1.Close();
            grd_Per_View.RefreshData();
            grd_Per.RefreshDataSource();
            grd_Per_View.FocusedRowHandle = 0;
        }

        private void display_Sales_Meeting()
        {
            //=====
            lst_M_Date.Items.Clear();

            dr_2 = f_om_sales_meeting.get_Sales_Meeting(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_2.HasRows)
            {
                dr_2.Read();
                lst_M_Date.Items.Add(Common.convert_8_DateTime(dr_2["M_DATE"].ToString().Trim()) + " (" + dr_2["SALES_ID"].ToString().Trim() + ")");
                dtm_Meeting_DT.Text = dr_2["M_DATE"].ToString().Trim();

                while (dr_2.Read())
                {
                    lst_M_Date.Items.Add(Common.convert_8_DateTime(dr_2["M_DATE"].ToString().Trim()) + " (" + dr_2["SALES_ID"].ToString().Trim() + ")");
                }
            }
            dr_2.Close();

            /*dr_Sales_ID = f_om_sales_meeting.get_Sales_Meeting_Write_List(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_Sales_ID.HasRows)
            {
                while (dr_Sales_ID.Read())
                {
                    cbo_Sales_ID.Properties.Items.Add(dr_Sales_ID["sales_id"].ToString().Trim());
                }
            }
            dr_Sales_ID.Close();*/

            //=====
            cmd_Sub_Search_Click(null, null);
        }

        private void cmd_Sub_Search_Click(object sender, EventArgs e)
        {
            //=====
            int i = 0;
            string sRelated_User = "";
            string[] a_Related_User_List;
            
            //=====
            mom_Meet_Contents.Text = "";

            //=====
            dr_1 = f_om_sales_meeting.get_Sales_Meeting(pop_Cust_ID.Text.Trim(), dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", ""), sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                mom_Meet_Contents.Text = dr_1["M_CONTENTS"].ToString().Trim();
                sRelated_User = dr_1["RELATED_USER"].ToString().Trim();
            }
            dr_1.Close();

            //===== 연관 SalesMan 보이기
            if (sRelated_User != "")
            {
                a_Related_User_List = sRelated_User.Split(' ');

                foreach(var sUser in a_Related_User_List)
                {
                    i = 0;
                    foreach (CheckedListBoxItem Item in chklst_SalesMan_List.Items)
                    {
                        if (Item.ToString().Substring(0, 3) == sUser)
                        {
                            chklst_SalesMan_List.SetItemChecked(i, true);
                        }
                        i++;
                    }
                }
            }
            else
            {
                i = 0;
                foreach (CheckedListBoxItem Item in chklst_SalesMan_List.Items)
                {
                    chklst_SalesMan_List.SetItemChecked(i, false);
                    
                    i++;
                }
            }

            Application.DoEvents();
        }

        private void cmd_D_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sQuo = "", sQuo_Date = "", sTran = "", sSales_No = "", sFinish = "";
            string sImsi;
            string chkSOP = null;

            //=====
            if (cbo_S_Method.Text == "")
            {
                XtraMessageBox.Show("Shipment Method not Selected...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                cbo_S_Method.Focus();
                return;
            }

            if (txt_S_Area.Text.Trim() == "" || txt_Volume.Text.Trim() == "" || txt_N_Revenue.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory clause...[ Sales Area, Volume, Net Revenue ]...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_S_Area.Focus();
                return;
            }

            if (chk_Quo.Checked == true && (dtm_Quo.Text == "" || dtm_Quo.Text.Substring(0,1) == "_"))
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory clause...[ Quotation Date ]...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                dtm_Quo.Focus();
                return;
            }

            grd_View.RefreshData();

            //=====
            sFinish = "";

            if (chk_Quo.Checked == true) sQuo = "Y";
            if (chk_Tran.Checked == true) sTran = "Y";

            if (chk_Finish.Checked == true)
            {
                if (sQuo == "Y" && sTran == "Y")
                {
                    if ((cbo_S_Method.Text == "Ocean Import" || cbo_S_Method.Text == "Air Import") && cbo_Sales_Type.Text == "FREE")  
                    {
                        //===== 모든 수입화물 이면서 FREE Cargo 이면서 Booking Note 를 안만들어도 되는 경우
                        sFinish = "Y";
                    }
                    else
                    {
                        //===== 그외 Cargo는 Booking Note 에 Sales No 기록으로 파악
                        sImsi = get_Process_Arrange_Repeat(txt_Sales_No.Text, sDBO_Set);
                        if (Int32.Parse(sImsi) >= 1)
                            sFinish = "Y";
                        else
                            XtraMessageBox.Show("Booking Note 와 Sales No 가 연계되지 않았습니다...!   ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    XtraMessageBox.Show("Quotation/Transition 완료 후 저장 됩니다...!   ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    sFinish = "";
                }
            }

            if (txt_Sales_No.Text == "")
            {
                //===== Sales No 가 없는 경우
                if (grd_View.DataRowCount != 0)
                    grd_View.DeleteRow(grd_View.DataRowCount -1);

                grd_View.AddNewRow();
                iRowHandle = grd_View.GetRowHandle(grd_View.DataRowCount);
                if (grd_View.IsNewItemRow(iRowHandle))
                {
                    //=====
                    if (dtm_Quo.Text.Substring(0, 1) == "_")
                    {
                        sQuo_Date = "";
                        sQuo = "";
                    }
                    else
                        sQuo_Date = dtm_Quo.Text;

                    grd_View.SetRowCellValue(iRowHandle, "s_method", cbo_S_Method.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "type", cbo_Type.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "sales_type", cbo_Sales_Type.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "sales_area", txt_S_Area.Text.Trim().Replace("'", "`").ToString());
                    grd_View.SetRowCellValue(iRowHandle, "volume", txt_Volume.Text.Trim().Replace("'", "`").ToString());
                    grd_View.SetRowCellValue(iRowHandle, "n_revenue", txt_N_Revenue.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "quotation", sQuo);
                    grd_View.SetRowCellValue(iRowHandle, "quotation_date", sQuo_Date);
                    grd_View.SetRowCellValue(iRowHandle, "transition", sTran);
                    grd_View.SetRowCellValue(iRowHandle, "need", mom_Needs.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "fail", mom_Fail_Reason.Text.Trim());
                    grd_View.SetRowCellValue(iRowHandle, "finish", sFinish);
                    grd_View.SetRowCellValue(iRowHandle, "sop", "");
                    grd_View.SetRowCellValue(iRowHandle, "remark", mom_REMARK.Text.Trim());

                }

                grd_View.AddNewRow();
            }
            else
            {
                //===== Sales No 가 존재하는 경우
                for (int i = 0; i <= grd_View.DataRowCount - 1; i++)
                {
                    sSales_No = grd_View.GetRowCellValue(i, grd_View.Columns["sales_no"]).ToString();

                    if (txt_Sales_No.Text.Trim() == sSales_No)
                    {
                        //=====
                        if (dtm_Quo.Text != "")
                        {
                            if (dtm_Quo.Text.Substring(0, 1) == "_")
                            {
                                sQuo_Date = "";
                                sQuo = "";
                            }
                            else
                                sQuo_Date = dtm_Quo.Text;
                        }

                        grd_View.SetRowCellValue(i, "s_method", cbo_S_Method.Text.Trim());
                        grd_View.SetRowCellValue(i, "type", cbo_Type.Text.Trim());
                        grd_View.SetRowCellValue(i, "sales_type", cbo_Sales_Type.Text.Trim());
                        grd_View.SetRowCellValue(i, "sales_area", txt_S_Area.Text.Trim().Replace("'", "`").ToString());
                        grd_View.SetRowCellValue(i, "volume", txt_Volume.Text.Trim().Replace("'", "`").ToString());
                        grd_View.SetRowCellValue(i, "n_revenue", txt_N_Revenue.Text.Trim());
                        grd_View.SetRowCellValue(i, "quotation", sQuo);
                        grd_View.SetRowCellValue(i, "quotation_date", sQuo_Date);
                        //grd_View.SetRowCellValue(i, "transition", sTran);
                        grd_View.SetRowCellValue(i, "need", mom_Needs.Text.Trim());
                        grd_View.SetRowCellValue(i, "fail", mom_Fail_Reason.Text.Trim());
                        grd_View.SetRowCellValue(i, "finish", sFinish);
                        grd_View.SetRowCellValue(i, "remark", mom_REMARK.Text.Trim());

                        chkSOP = f_om_sales_sop.check_Data(sSales_No);
                        if (chkSOP == "Y")
                        {
                            grd_View.SetRowCellValue(i, "transition", "Y");
                            grd_View.SetRowCellValue(i, "sop", "Y");
                        }
                        else
                        {
                            grd_View.SetRowCellValue(i, "transition", sTran);
                            grd_View.SetRowCellValue(i, "sop", "");
                        }

                        break;
                    }
                }
            }

            grd_View.RefreshData();
            Application.DoEvents();

            //=====
            cbo_S_Method.Focus();
        }

        private void cmd_D_Delete_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle = grd_View.FocusedRowHandle;
            string sSales_No = "", sResult = "";

            //=====
            if (iRowHandle >= 0)
                sSales_No = grd_View.GetRowCellValue(iRowHandle, "sales_no").ToString();

            if (sSales_No == "")
                grd_View.DeleteRow(grd_View.FocusedRowHandle);
            else
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to shipment detail delete it...?   ", "[ Shipment Detail Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                sResult = f_om_sales_detail.delete_Sales_Detail(pop_Cust_ID.Text.Trim(), sSales_No);

                //===== Sales Detail
                cmd_Search_Click(null, null);
            }
        }

        private void sales_Detail_Save()
        {
            //=====
            string sSales_No = "";
            string sResult, sShip_Type, sShip_Gubun, sSales_Type, sSales_Area, sVolume, sNet_Reve, sQuo, sQuo_Date, sTran, sNeed, sFail, sFinish, sRemark;
            string chkSOP = null;

            //=====
            for (int i = 0; i <= grd_View.DataRowCount - 1; i++)
            {
                sSales_No = grd_View.GetRowCellValue(i, "sales_no").ToString().Trim();

                sShip_Type = grd_View.GetRowCellValue(i, "s_method").ToString().Trim();
                if (sShip_Type == "Ocean Export") sShip_Type = "OE";
                if (sShip_Type == "Ocean Import") sShip_Type = "OI";
                if (sShip_Type == "Air Export") sShip_Type = "AE";
                if (sShip_Type == "Air Import") sShip_Type = "AI";
                if (sShip_Type == "Triangle") sShip_Type = "TT";
                if (sShip_Type == "NONE") sShip_Type = "NN";

                sShip_Gubun = grd_View.GetRowCellValue(i, "type").ToString().Trim();

                sSales_Type = grd_View.GetRowCellValue(i, "sales_type").ToString().Trim();
                if (sSales_Type == "NOMI") sSales_Type = "O";
                if (sSales_Type == "SALES") sSales_Type = "S";
                if (sSales_Type == "FREE") sSales_Type = "F";
                if (sSales_Type == "LEAD") sSales_Type = "L";
                if (sSales_Type == "NONE") sSales_Type = "N";

                sSales_Area = grd_View.GetRowCellValue(i, "sales_area").ToString().Trim();
                sVolume = grd_View.GetRowCellValue(i, "volume").ToString().Trim();
                sNet_Reve = grd_View.GetRowCellValue(i, "n_revenue").ToString().Trim();
                sQuo = grd_View.GetRowCellValue(i, "quotation").ToString().Trim();

                sQuo_Date = grd_View.GetRowCellValue(i, "quotation_date").ToString().Trim();
                sQuo_Date = sQuo_Date.Replace("-", "").Replace("_", "");

                chkSOP = f_om_sales_sop.check_Data(sSales_No);
                if (chkSOP == "Y")
                {
                    sTran = "Y";
                }
                else
                {
                    sTran = grd_View.GetRowCellValue(i, "transition").ToString().Trim();
                }
                
                sNeed = grd_View.GetRowCellValue(i, "need").ToString().Trim();
                sFinish = grd_View.GetRowCellValue(i, "finish").ToString().Trim();
                sFail = grd_View.GetRowCellValue(i, "fail").ToString().Trim();
                sRemark = grd_View.GetRowCellValue(i, "remark").ToString().Trim();

                if (sShip_Type != "")
                {
                    if (sSales_No == "")
                    {
                        //===== Insert
                        sSales_No = f_co_set_no.getSetNo_1("SALES");

                        sResult = f_om_sales_detail.save_Sales_Detail(pop_Cust_ID.Text.Trim(), sSales_No, sShip_Type, sShip_Gubun, sSales_Type,
                                                                      sSales_Area,             sVolume,   sNet_Reve,  sQuo,        sQuo_Date,
                                                                      sTran,                   sNeed,     sFail,      sFinish,     pop_FM_Sales.Text.Trim(),
                                                                      sRemark);
                    }
                    else
                    {
                        //===== Update
                        sResult = f_om_sales_detail.update_Sales_Detail(pop_Cust_ID.Text.Trim(), sSales_No, sShip_Type, sShip_Gubun, sSales_Type,
                                                                        sSales_Area,             sVolume,   sNet_Reve,  sQuo,        sQuo_Date,
                                                                        sTran,                   sNeed,     sFail,      sFinish,     pop_FM_Sales.Text.Trim(),
                                                                        sRemark);
                    }
                }
            }
        }

        private void grd_List_Click(object sender, EventArgs e)
        {
            //=====
            string sTemp = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                txt_Sales_No.Text = grd_View.GetRowCellValue(rowHandle, "sales_no").ToString();
                cbo_S_Method.Text = grd_View.GetRowCellValue(rowHandle, "s_method").ToString();
                cbo_Type.Text = grd_View.GetRowCellValue(rowHandle, "type").ToString();
                cbo_Sales_Type.Text = grd_View.GetRowCellValue(rowHandle, "sales_type").ToString();
                txt_S_Area.Text = grd_View.GetRowCellValue(rowHandle, "sales_area").ToString();
                txt_Volume.Text = grd_View.GetRowCellValue(rowHandle, "volume").ToString();
                txt_N_Revenue.Text = grd_View.GetRowCellValue(rowHandle, "n_revenue").ToString();

                sTemp = grd_View.GetRowCellValue(rowHandle, "quotation").ToString();
                if (sTemp == "Y")
                    chk_Quo.Checked = true;
                else
                    chk_Quo.Checked = false;

                sTemp = grd_View.GetRowCellValue(rowHandle, "quotation_date").ToString().Trim();
                dtm_Quo.Text = sTemp;
                
                sTemp = grd_View.GetRowCellValue(rowHandle, "transition").ToString();
                if (sTemp == "Y")
                    chk_Tran.Checked = true;
                else
                    chk_Tran.Checked = false;

                sTemp = grd_View.GetRowCellValue(rowHandle, "finish").ToString();
                if (sTemp == "Y")
                    chk_Finish.Checked = true;
                else
                    chk_Finish.Checked = false;

                mom_Needs.Text = grd_View.GetRowCellValue(rowHandle, "need").ToString();
                mom_Fail_Reason.Text = grd_View.GetRowCellValue(rowHandle, "fail").ToString();
                mom_REMARK.Text = grd_View.GetRowCellValue(rowHandle, "remark").ToString();
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void txt_N_Revenue_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (!(Char.IsDigit(e.KeyChar)) && e.KeyChar != 8 && e.KeyChar != 45 && e.KeyChar != 46) //8:백스페이스,45:마이너스,46:소수점
            {
                e.Handled = true;
            }
        }

        private void grd_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "n_revenue")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,##0}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "quotation_date")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "") e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
            }
        }

        private void grd_View_CustomDrawCell(object sender, DevExpress.XtraGrid.Views.Base.RowCellCustomDrawEventArgs e)
        {
            if (e.Column.FieldName == "process")
            {
                if (e.DisplayText == "Fail")
                    e.Appearance.ForeColor = Color.Red;
                else
                {
                    if (e.DisplayText == "Search" || e.DisplayText == "Contact")
                        e.Appearance.ForeColor = Color.Olive;

                    if (e.DisplayText == "Quotation" || e.DisplayText == "Need")
                        e.Appearance.ForeColor = Color.Black;

                    if (e.DisplayText == "Transition" || e.DisplayText == "Finish" || e.DisplayText == "Arrange" || e.DisplayText == "Repeat")
                        e.Appearance.ForeColor = Color.Blue;
                }
            }

            if (e.Column.FieldName == "fail")
                e.Appearance.ForeColor = Color.Red;
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            if (cbo_Gubun_DBO.Text.Trim() == "IND" || cbo_Gubun_DBO.Text.Trim() == "VNM")
            {
                XtraMessageBox.Show("IND or VNM View is Only Possible...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (txt_WriteBy.Text.Trim() == "")
            {
                XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (chk_Secu_Sales.Checked == true)
            {
                if (Common.comVarUser_Info_Check != "Y")
                {
                    if (Common.comVarUserID != txt_WriteBy.Text.Trim())
                    {
                        XtraMessageBox.Show("There is not an authority...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        Cursor.Current = Cursors.Default;
                        return;
                    }
                }
            }
            

            //=====
            string sResult = "";

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Customer Code not found.   not Save...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_Lock.Checked == true)
            {
                XtraMessageBox.Show("Data Closed.    not Save...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to all delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sResult = f_om_sales.delete_Sales(pop_Cust_ID.Text.Trim());
            sResult = f_om_sales_detail.delete_Sales_Detail(pop_Cust_ID.Text.Trim());
            sResult = f_om_sales_meeting.delete_Sales_Meeting(pop_Cust_ID.Text.Trim());
            sResult = f_om_sales_ptn_detail.delete_PTN_Detail(pop_Cust_ID.Text.Trim());

            //=====
            formClear();

            //=====
            pop_Cust_ID.Focus();
        }

        private void cmd_Contents_Auto_Input_Click(object sender, EventArgs e)
        {
            //=====
            string sTemp = "1. General" + "\r\n" + "\r\n" + "2. Key Business" + "\r\n" + "\r\n" + "3. Areas of Business" + "\r\n" + "\r\n" + "4. Strengths" + "\r\n" + "\r\n" +
                           "5. Total Staff" + "\r\n" + "\r\n" + "6. Branch location" + "\r\n" + "\r\n" + "7. Other Information";
            //=====
            mom_Contents_Auto_Input.Text = "";
            mom_Contents_Auto_Input.Text = sTemp;
        }

        private void chk_Quo_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            //if (chk_Quo.Checked == true) dtm_Quo.Focus();
        }

        private void display_Sales_PTN_Detail()
        {
            //=====
            mom_Contents_Auto_Input.Text = "";

            //=====
            dr_1 = f_om_sales_ptn_detail.get_Sales_PTN_Detail(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                mom_Contents_Auto_Input.Text = dr_1["PTN_DETAIL"].ToString().Trim();
            }
            dr_1.Close();
        }

        private void cmd_Delete_Contents_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Customer Code not found.   not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (dtm_Meeting_DT.Text.Trim() == "")
            {
                XtraMessageBox.Show("Meeting date not found.   not Delete...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("(" + dtm_Meeting_DT.Text + ") " + "Would you like to delete(Meeting Contents) it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sResult = f_om_sales_meeting.delete_Sales_Meeting(pop_Cust_ID.Text.Trim(), dtm_Meeting_DT.Text.Trim().Replace("-", "").Replace("_", ""));

            display_Sales_Meeting();
        }

        private void lst_M_Date_Click(object sender, EventArgs e)
        {
            //=====
            lst_M_Date_DoubleClick(null, null);
        }

        private void lst_M_Date_DoubleClick(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            if (lst_M_Date.Text.Trim().Length > 0)
            {
                dtm_Meeting_DT.Text = lst_M_Date.Text.Substring(0, 10);
                dtm_Meeting_DT.Focus();

                //=====
                cmd_Sub_Search_Click(null, null);
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Delete_PTN_Detail_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            if (mom_Contents_Auto_Input.Text != "")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Customer / Partner detail delete it...?   ", "[ Customer / Partner detail Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                sResult = f_om_sales_ptn_detail.delete_PTN_Detail(pop_Cust_ID.Text.Trim());

                //===== Sales Detail
                cmd_Search_Click(null, null);
            }
        }

        private void chk_Temp_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";

            if(chk_Temp.Checked == true)
            {
                cmd_Temp_Code.Enabled = true;
                cmd_Change_Code.Enabled = true;
            }
            else
            {
                cmd_Temp_Code.Enabled = false;
                cmd_Change_Code.Enabled = false;
                txt_Cust_Name.Properties.ReadOnly = false;
            }
        }

        private void cmd_Temp_Code_Click(object sender, EventArgs e)
        {
            //=====
            string sTemp_Code = "";

            //=====
            sTemp_Code = f_co_set_no.getSetNo_1("TEMP");
            pop_Cust_ID.Text = sTemp_Code;

            //=====
            txt_Cust_Name.Properties.ReadOnly = false;
            txt_Cust_Name.Focus();
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            dtm_Quo.EditValue = null;
        }

        private void dtm_Quo_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Quo.Text != "")
            {
                if (dtm_Quo.Text.Substring(0, 1) == "0" || dtm_Quo.Text.Substring(0, 1) == "_") dtm_Quo.EditValue = null;
            }
        }

        private void dtm_Meeting_DT_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Meeting_DT.Text != "")
            {
                if (dtm_Meeting_DT.Text.Substring(0, 1) == "0" || dtm_Meeting_DT.Text.Substring(0, 1) == "_") dtm_Meeting_DT.EditValue = null;
            }
        }

        private void cbo_S_Method_TextChanged(object sender, EventArgs e)
        {
            //=====
            if (cbo_S_Method.Text == "NONE")
            {
                cbo_Type.Text = "NONE";
                cbo_Sales_Type.Text = "NONE";
                txt_S_Area.Text = "NONE";
                txt_Volume.Text = "NONE";
                txt_N_Revenue.Text = "0";

                cmd_D_Insert.Focus();
            }
        }

        private void chk_Finish_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            //if (chk_Finish.Checked == true)
            //    XtraMessageBox.Show("1회성 Cargo, None Booking Note Cargo 로 Quotation/Transition 완료 후 저장 됩니다...!   ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void dtm_Quo_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_D_Insert.Focus();
        }

        private void cmd_Change_Code_Click(object sender, EventArgs e)
        {
            //=====
            string sTemp_Code_Flag = "N";

            //=====
            SqlDataReader dr_1;

            //=====
            if (txt_Cust_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Change Code not Found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_Cust_ID.Focus();
                return;
            }

            if (grd_View.RowCount == 0)
            {
                XtraMessageBox.Show("교체 대상 Code 정보가 충분치 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_Cust_ID.Focus();
                return;
            }

            //=====
            dr_1 = f_om_sales.get_Sales(pop_Cust_ID.Text, sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                sTemp_Code_Flag = dr_1["TEMP_CODE"].ToString();
            }
            dr_1.Close();

            if (sTemp_Code_Flag != "Y")
            {
                XtraMessageBox.Show("교체 대상 임시 Code 가 아닙니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_Cust_ID.Focus();
                return;
            }

            //=====
            txt_Curr_Code.Text = pop_Cust_ID.Text;
            txt_Curr_Name.Text = txt_Cust_Name.Text;
            pop_CH_Code.Text = "";
            txt_CH_Name.Text = "";
            pnl_CH_Code.Location = new Point(371, 45);
            pnl_CH_Code.Visible = true;

        }

        private void cmd_CH_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_CH_Code.Visible = false;
        }

        private void cmd_CH_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            SqlDataReader dr_1;
            
            //=====
            if (txt_Curr_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Current Code not Found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (txt_CH_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Change Code not Found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            dr_1 = f_om_sales.get_Sales(pop_CH_Code.Text, sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Close();
                XtraMessageBox.Show("이미 Sales Database 상에 사용된 고객 Code 입니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            dr_1.Close();

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Are you sure you want to proceed with the Change Code...?   ", "[ Change Code]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            sResult = f_om_sales.update_Sales_Change_Code(txt_Curr_Code.Text, pop_CH_Code.Text, txt_CH_Name.Text.Trim());
            sResult = f_om_sales_detail.update_Sales_Detail_Change_Code(txt_Curr_Code.Text, pop_CH_Code.Text);
            sResult = f_om_sales_meeting.update_Sales_Meeting_Change_Code(txt_Curr_Code.Text, pop_CH_Code.Text);
            sResult = f_om_sales_ptn_detail.update_PTN_Detail_Change_Code(txt_Curr_Code.Text, pop_CH_Code.Text);

            //=====
            chk_Temp.Checked = false;
            pop_Cust_ID.Text = pop_CH_Code.Text;
            txt_Cust_Name.Text = txt_CH_Name.Text.Trim();
            
            cmd_Search_Click(null, null);

            //=====
            pnl_CH_Code.Visible = false;
            Cursor.Current = Cursors.Default;
        }

        private void pop_CH_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_CH_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_CH_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_CH_Code.Text == "")
            {
                txt_CH_Name.Text = "";
                return;
            }

            //===== 일반 Code 가져 올 경우
            dt_1 = f_co_customer.get_Customer(pop_CH_Code.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                //=====
                txt_CH_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_CH_Code.Text = "";
                txt_CH_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void pop_CH_Code_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer_Multi(" 'S', 'C', 'N', 'P' ");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CHANGE CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_SOP_Input_Click(object sender, EventArgs e)
        {
            string sShip_Type = null;
            int sSales_Flag = 0;

            frmSales_Input_SOP _frm = new frmSales_Input_SOP();
            
            switch (cbo_S_Method.Text.Trim())
            {
                case "Ocean Export" : sShip_Type="OE"; break;
                case "Ocean Import" : sShip_Type="OI"; break;
                case "Triangle" : sShip_Type="TT";break;
                case "Air Export" : sShip_Type="AE";break;
                case "Air Import" : sShip_Type="AI";break;
                default: sShip_Type = "NN"; break;
            }

            if (txt_Sales_No.Text != "" && cbo_S_Method.Text!="NONE")
            {
                _frm.txt_Cust_Code.Text = pop_Cust_ID.Text.Trim();
                _frm.txt_Cust_Name.Text = txt_Cust_Name.Text.Trim();
                _frm.txt_Sales_No.Text = txt_Sales_No.Text.Trim();
                _frm.lab_Ship_Method.Text = sShip_Type;
                _frm.txt_Ship_Type.Text = cbo_S_Method.Text.Trim();

                if (sShip_Type == "OE" || sShip_Type == "OI" || sShip_Type == "TT")
                {
                    _frm.cbo_Mode.Text = "FCL";
                }
                else
                {
                    _frm.cbo_Mode.Text = "AIR";
                }

                _frm.cbo_Incoterms.Text = cbo_Type.Text.Trim();
                _frm.search_Sales_SOP(txt_Sales_No.Text.Trim());

                dr_2 = f_om_sales_detail.get_Sales_Detail(pop_Cust_ID.Text.Trim());
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        //=====
                        if (sSales_Flag == 0)
                        {
                            if (_frm.txt_Sales_No.Text.Trim() != dr_2["SALES_NO"].ToString().Trim())
                            {
                                _frm.cbo_Sop_List.Text = dr_2["SALES_NO"].ToString().Trim();
                                sSales_Flag++;
                            }
                        }

                        if (_frm.txt_Sales_No.Text.Trim() != dr_2["SALES_NO"].ToString().Trim())
                        {
                            _frm.cbo_Sop_List.Properties.Items.Add(dr_2["SALES_NO"].ToString().Trim());
                        }
                    }
                }

                _frm.StartPosition = FormStartPosition.CenterScreen;
                _frm.ShowDialog();
                
            }
        }

        private void frmSales_Input_Load(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserID == "WDK" || Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀")
                chk_BookMark.Enabled = true;
            else
                chk_BookMark.Enabled = false;
        }

        private void cmd_ALL_View_Click(object sender, EventArgs e)
        {
            //=====
            string s_M_date = "", s_M_Content = "";

            //=====
            mom_ALL_View.Text = "";

            //=====
            dr_1 = f_om_sales_meeting.get_Sales_Meeting(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                //=====
                s_M_date = ""; s_M_Content = "";

                while (dr_1.Read())
                {
                    s_M_date = dr_1["M_DATE"].ToString().Trim();
                    s_M_Content = dr_1["M_CONTENTS"].ToString().Trim();

                    if (s_M_date != "")
                    {
                        if (mom_ALL_View.Text == "")
                            mom_ALL_View.Text = "[ " + Common.convert_8_DateTime(s_M_date) + " ]" + "\r\n" + s_M_Content;
                        else
                            mom_ALL_View.Text = mom_ALL_View.Text + "\r\n" + "\r\n" + "[ " + Common.convert_8_DateTime(s_M_date) + " ]" + "\r\n" + s_M_Content;
                    }
                }
            }
            dr_1.Close();

            //=====
            pnl_Meeting.Location = new Point(90, 20);
            pnl_Meeting.Visible = true;

            //mom_ALL_View.Focus();
        }

        private void cmd_View_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Meeting.Visible = false;
        }

        private void cmd_Quotation_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_Sales_No.Text.Trim() == "") return;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            if (_frmQuotation_Input == null) _frmQuotation_Input = new frmQuotation_Input();
            if (_frmQuotation_Input.IsDisposed == true) _frmQuotation_Input = new frmQuotation_Input();

            if (Properties.Settings.Default.Multi_Window != "Y")
            {
                if (Common.formIsExist(_frmQuotation_Input.GetType(), frmMain._Main_Frm))
                {
                    _frmQuotation_Input = new frmQuotation_Input();
                    _frmQuotation_Input.MdiParent = this.MdiParent;
                    _frmQuotation_Input.txt_Sales_No.Text = txt_Sales_No.Text.Trim();

                    dr_1 = f_sl_quo_main.get_Quo_Main_SalesNo(txt_Sales_No.Text.Trim());

                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        _frmQuotation_Input.txt_Quotation_No.Text = dr_1["quo_no"].ToString().Trim();
                        _frmQuotation_Input.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frmQuotation_Input.cbo_Ship_Method.Text = cbo_S_Method.Text.Trim();
                        _frmQuotation_Input.cbo_Terms.Text = cbo_Type.Text.Trim();
                        _frmQuotation_Input.cbo_Sales_Type.Text = cbo_Sales_Type.Text.Trim();
                        _frmQuotation_Input.pop_Cust_ID.Text = pop_Cust_ID.Text.Trim();
                        _frmQuotation_Input.txt_Cust_Name.Text = txt_Cust_Name.Text.Trim();
                        _frmQuotation_Input.txt_PIC_Name.Text = txt_Cust_PIC.Text.Trim();
                    }

                    dr_1.Close();

                    _frmQuotation_Input.Show();
                }
                else
                {
                    _frmQuotation_Input.MdiParent = this.MdiParent;
                    _frmQuotation_Input.txt_Sales_No.Text = txt_Sales_No.Text.Trim();

                    dr_1 = f_sl_quo_main.get_Quo_Main_SalesNo(txt_Sales_No.Text.Trim());

                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        _frmQuotation_Input.txt_Quotation_No.Text = dr_1["quo_no"].ToString().Trim();
                        _frmQuotation_Input.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frmQuotation_Input.cbo_Ship_Method.Text = cbo_S_Method.Text.Trim();
                        _frmQuotation_Input.cbo_Terms.Text = cbo_Type.Text.Trim();
                        _frmQuotation_Input.cbo_Sales_Type.Text = cbo_Sales_Type.Text.Trim();
                        _frmQuotation_Input.pop_Cust_ID.Text = pop_Cust_ID.Text.Trim();
                        _frmQuotation_Input.txt_Cust_Name.Text = txt_Cust_Name.Text.Trim();
                        _frmQuotation_Input.txt_PIC_Name.Text = txt_Cust_PIC.Text.Trim();
                    }

                    dr_1.Close();
                    _frmQuotation_Input.Show();
                }
            }
            else
            {
                frmQuotation_Input _frm = new frmQuotation_Input();
                _frm.MdiParent = this.MdiParent;
                _frm.txt_Sales_No.Text = txt_Sales_No.Text.Trim();
                
                dr_1 = f_sl_quo_main.get_Quo_Main_SalesNo(txt_Sales_No.Text.Trim());

                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    _frm.txt_Quotation_No.Text = dr_1["quo_no"].ToString().Trim();
                    _frm.cmd_Search_Click(null, null);
                }
                else
                {
                    _frm.cbo_Ship_Method.Text = cbo_S_Method.Text.Trim();
                    _frm.cbo_Terms.Text = cbo_Type.Text.Trim();
                    _frm.cbo_Sales_Type.Text = cbo_Sales_Type.Text.Trim();
                    _frm.pop_Cust_ID.Text = pop_Cust_ID.Text.Trim();
                    _frm.txt_Cust_Name.Text = txt_Cust_Name.Text.Trim();
                    _frm.txt_PIC_Name.Text = txt_Cust_PIC.Text.Trim();
                }

                dr_1.Close();
                
                _frm.Show();

                Cursor.Current = Cursors.Default;
            }
        
        }

        private void cbo_Gubun_DBO_Leave(object sender, EventArgs e)
        {
            if (cbo_Gubun_DBO.Text.Trim() == "KOR") sDBO_Set = "";
            if (cbo_Gubun_DBO.Text.Trim() == "IND") sDBO_Set = "FLOGIS_IND.DBO.";
            if (cbo_Gubun_DBO.Text.Trim() == "VNM") sDBO_Set = "FLOGIS_VNM.DBO.";
        }

        private void chk_BookMark_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            if (Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserID == "WDK" || Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀")
            {
                //=====
                if (cbo_Gubun_DBO.Text.Trim() == "KOR") sDBO_Set = "";
                if (cbo_Gubun_DBO.Text.Trim() == "IND") sDBO_Set = "FLOGIS_IND.DBO.";
                if (cbo_Gubun_DBO.Text.Trim() == "VNM") sDBO_Set = "FLOGIS_VNM.DBO.";
                if (cbo_Gubun_DBO.Text.Trim() == "CHN") sDBO_Set = "FLOGIS_CHN.DBO.";

                //=====
                if (txt_WriteBy.Text.Trim() == "") return;

                //=====
                if (chk_BookMark.CheckState == CheckState.Checked)
                {
                    DialogResult sYesNo = XtraMessageBox.Show("관심 고객으로 등록 하시겠습니까...?   ", "[ 등록 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    sResult = f_om_sales.update_Sales_Interest_Customer(pop_Cust_ID.Text.Trim(), "Y");
                }
                else
                {
                    DialogResult sYesNo = XtraMessageBox.Show("관심 고객 해제 하시겠습니까...?   ", "[ 해제 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                        return;

                    sResult = f_om_sales.update_Sales_Interest_Customer(pop_Cust_ID.Text.Trim(), "");
                }

                //=====
                cmd_Search_Click(null, null);
            }
        }

        private void labelControl13_Click(object sender, EventArgs e)
        {
            //fun_Save_Related_SalesMan();


            //foreach (CheckedListBoxItem Item in chklst_SalesMan_List.Items)
            //{
            //    if (Item.CheckState == CheckState.Checked)
            //    {
            //        MessageBox.Show(Item.ToString());
            //    }
            //}


            //int i = 0;
            //string sSales_List = "SJY, CEA";

            //foreach (string sSales in sSales_List)
            //{

            //}

            //foreach (CheckedListBoxItem Item in chklst_SalesMan_List.Items)
            //{
            //    if (Item.ToString().Substring(0, 3) == "SJY")
            //    {
            //        chklst_SalesMan_List.SetItemChecked(i, true);
            //    }
            //    i++;
            //}

            //string[] set = s.Split(new char[] { ';' });
            //foreach (var item in set)
            //{
            //    for (int i = 0; i < chkList.ItemCount; i++)
            //    {
            //        if (item == chkList.Items[i].Value.ToString())
            //            chkList.SetItemCheckState(i, CheckState.Checked);
            //        else
            //            chkSymptomList.SetItemCheckState(i, CheckState.Unchecked);
            //    }
            //}  

            //string phrase = "The quick brown fox jumps over the lazy dog.";
            //string[] words = phrase.Split(' ');
            
            //foreach (var word in words)
            //{
            //    MessageBox.Show(word);
            //}


        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            chk_Temp.Checked = false;
            formClear();
        }

        

        

        
        

        



    }
}