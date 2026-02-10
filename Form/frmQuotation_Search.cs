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

using F_LOGIS_CODE.SQL;

using OMS.SQL;
using F_LOGIS_CODE.CommonA;
namespace OMS.Form
{
    public partial class frmQuotation_Search : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_Quotation_Search = new DataTable();
        DataTable dt_1 = new DataTable();

        public frmQuotation_Search()
        {
            InitializeComponent();

            dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMM") + "01");
            dtm_Date2.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));
        }

        private void pop_POD_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sCust_ID = "", sPOL_ID = "", sPOD_ID = "";
            string sSearch_Flag = "";
            string sDate1 = "", sDate2 = "";
            string sValidity = "";
            string sCheck_Validity = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            grd_List.DataSource = null; Application.DoEvents();
            grd_List_View.ClearGrouping();

            //=====
            if (chk_Validity.Checked == true) sCheck_Validity = "Y";

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");
            
            sCust_ID = pop_Cust_ID.Text.Trim();
            sPOL_ID = pop_POL_ID.Text.Trim();
            sPOD_ID = pop_POD_ID.Text.Trim();

            //=====
            if (sDate1 == "" || sDate2 == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory clause...[ Quotation Date ]...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //if (sDate1 == "") dtm_Date1.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMM") + "01");
            //if (sDate2 == "") dtm_Date2.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));

            //===== CHECK VALIDITY : V
            if (sDate1 != "" && sDate2 != "" && pop_FM.Text.Trim() != "" && sCheck_Validity == "Y") sSearch_Flag = "V_FM_PIC";
            else if (sDate1 != "" && sDate2 != "" && pop_FM.Text.Trim() != "") sSearch_Flag = "FM_PIC";
            else if (sDate1 != "" && sDate2 != "" && sCheck_Validity == "Y") sSearch_Flag = "V_QUODATE";
            else if (sDate1 != "" && sDate2 != "") sSearch_Flag = "QUODATE";
 
            switch (sSearch_Flag.Trim())
            {
                case "V_QUODATE": dt_1 = f_sl_quo_main.get_Quo_Main_DateTime(sDate1, sDate2, "Y"); break;
                case "V_FM_PIC": dt_1 = f_sl_quo_main.get_Quo_Main_FM_PIC(sDate1, sDate2, pop_FM.Text.Trim(), "Y"); break;
                case "QUODATE": dt_1 = f_sl_quo_main.get_Quo_Main_DateTime(sDate1, sDate2, ""); break;
                case "FM_PIC": dt_1 = f_sl_quo_main.get_Quo_Main_FM_PIC(sDate1, sDate2, pop_FM.Text.Trim(), ""); break;
            }

            dt_1.Columns.Add("validitycheck", typeof(string));

            for (int i = 0; i < dt_1.Rows.Count; i++)
            {
                sValidity = dt_1.Rows[i]["validate"].ToString().Trim();

                if (sValidity.Length == 8)
                {
                    if (DateTime.Parse(Common.convert_8_DateTime(Common.GetSystemDate())) > DateTime.Parse(Common.convert_8_DateTime(sValidity)))
                    {
                        dt_1.Rows[i]["validitycheck"] = "N";
                    }
                    else
                    {
                        dt_1.Rows[i]["validitycheck"] = "Y";
                    }
                }
                else
                {
                    dt_1.Rows[i]["validitycheck"] = "N";
                }
            }

            grd_List.DataSource = dt_1;
            grd_List_View.RefreshData();
            grd_List_View.Columns["w_dt"].GroupIndex = 1; Application.DoEvents();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SHPR/CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Cust_ID.Text == "")
                {
                    txt_Cust_Name.Text = "";
                    pop_Cust_ID.Focus();
                    return;
                }

                //=====
                dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                    dt_1.Clear();
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Cust_Name.Text = "";
                    pop_Cust_ID.Focus();
                }
                pop_POL_ID.Focus();
            }
           
            dt_1.Dispose();
        }

        private void pop_POL_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POL_ID.Text == "")
                {
                    pop_POL_ID.Focus();
                    txt_POL_Name.Text = "";
                    return;
                }

                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD_ID.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POL_Name.Text = "";
                    pop_POL_ID.Text = "";
                    pop_POL_ID.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_POD_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POD_ID.Text == "")
                {
                    pop_POD_ID.Focus();
                    txt_POD_Name.Text = "";
                    return;
                }

                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD_ID.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POD_Name.Text = "";
                    pop_POD_ID.Text = "";
                    pop_POD_ID.Focus();
                }
                dt_1.Dispose();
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
                case "[ SHPR/CNEE CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD_ID.Text = sCode; break; }
                case "[ FORMAN USER CODE ]": { pop_FM.Text = sCode; break; }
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
            pop_POL_ID.ClosePopup();
            pop_POD_ID.ClosePopup();
            pop_FM.ClosePopup();
            dt_1.Dispose();
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sQuotation_No = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sQuotation_No = grd_List_View.GetRowCellValue(rowHandle, "quo_no").ToString();

                if (frmMain._frmQuotation_Input == null) frmMain._frmQuotation_Input = new frmQuotation_Input();
                if (frmMain._frmQuotation_Input.IsDisposed == true) frmMain._frmQuotation_Input = new frmQuotation_Input();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmMain._frmQuotation_Input.GetType(), frmMain._Main_Frm))
                    {
                        frmMain._frmQuotation_Input = new frmQuotation_Input();
                        frmMain._frmQuotation_Input.MdiParent = this.MdiParent;
                        frmMain._frmQuotation_Input.Show();
                        frmMain._frmQuotation_Input.txt_Quotation_No.Text = sQuotation_No;
                        frmMain._frmQuotation_Input.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        frmMain._frmQuotation_Input.MdiParent = this.MdiParent;
                        frmMain._frmQuotation_Input.Show();
                        frmMain._frmQuotation_Input.txt_Quotation_No.Text = sQuotation_No;
                        frmMain._frmQuotation_Input.cmd_Search_Click(null, null);
                    }
                }
                else
                {
                    frmQuotation_Input frm = new frmQuotation_Input();
                    frm.MdiParent = this.MdiParent;
                    frm.Show();
                    frm.txt_Quotation_No.Text = sQuotation_No;
                    frm.cmd_Search_Click(null, null);
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ENAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ FORMAN USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_1.Select(sArg_SQL_Text + " '%" + sArg_Key + "%' ");
            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_Help1.DataSource = dt_Imsi;
            }
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            switch (e.Column.FieldName)
            {
                case "ship_method":
                      sTemp = e.DisplayText.Trim();
                      switch (sTemp)
                      {
                          case "OE": e.DisplayText = "Ocean Export"; break;
                          case "OI": e.DisplayText = "Ocean Import"; break;
                          case "AE": e.DisplayText = "Air Export"; break;
                          case "AI": e.DisplayText = "Air Import"; break;
                          case "TT": e.DisplayText = "Triangle"; break;
                          case "NN": e.DisplayText = "NONE"; break;
                      }
                    break;

                case "sales_type":
                      sTemp = e.DisplayText.Trim();
                      switch (sTemp)
                      {
                          case "S": e.DisplayText = "SALES"; break;
                          case "O": e.DisplayText = "NOMI"; break;
                          case "F": e.DisplayText = "FREE"; break;
                          case "L": e.DisplayText = "LEAD"; break;
                          case "N": e.DisplayText = "NONE"; break;
                      }
                    break;

                case "cargo_type":
                     sTemp = e.DisplayText.Trim();
                     switch (sTemp)
                     {
                          case "F": e.DisplayText = "FCL"; break;
                          case "L": e.DisplayText = "LCL"; break;
                     }
                    break;

                case "w_dt":
                    sTemp = e.DisplayText.Trim();
                    if (sTemp.Length == 8)
                    {
                        e.DisplayText = Common.convert_8_DateTime(sTemp);
                    }
                    break;

                case "validate":
                    sTemp = e.DisplayText.Trim();
                    if (sTemp.Length == 8)
                    {
                       e.DisplayText = Common.convert_8_DateTime(sTemp);
                    }
                    break;
            }
        }

        private void frmQuotation_Search_Load(object sender, EventArgs e)
        {
            //=====
            cmd_Search_Click(null, null);
        }

        private void pop_FM_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FORMAN USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM.Text.Trim() == "") { txt_FM_Name.Text = ""; return; }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM.Text = "";
                txt_FM_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void txt_Search_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                pop_FM.Text = "";
                txt_FM_Name.Text = "";

                //=====
                search_Code_Grid_View("CUST_ID LIKE", "CUST_NAME LIKE", "POL_NAME LIKE", "POD_NAME LIKE", txt_Search.Text.Trim());
            }
        }

        private void Grid_Clear()
        {
            dt_1.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = dt_1;
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                   sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");

            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_List.DataSource = dt_Imsi;
            }
            else
            {
                XtraMessageBox.Show("Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                Grid_Clear(); Application.DoEvents();
                cmd_Search_Click(null, null);
            }
        }

        private void grd_List_View_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_List_DoubleClick(null, null);
            }
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //string sValidity = "";

            //sValidity = grd_List_View.GetRowCellValue(e.RowHandle, "validitycheck").ToString().Trim();

            //if (sValidity == "N")
            //{
            //    e.Appearance.ForeColor = Color.Gray;
            //}
            //else
            //{
            //    e.Appearance.ForeColor = Color.Blue;
            //}
        }

        private void cmd_G_Open_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.ExpandAllGroups();
        }

        private void cmd_G_Close_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.CollapseAllGroups();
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

        
        
    }
}