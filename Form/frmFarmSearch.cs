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
using DevExpress.XtraEditors.Repository;
using DevExpress.XtraEditors.Controls;
using DevExpress.XtraGrid.Views.Grid;

using F_LOGIS_CODE.SQL;

using OMS.SQL;
using System.IO;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmFarmSearch : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmFarmInput _frmFarmInput = null;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_Help = new DataTable();
        DataTable dt_Grid = new DataTable();
        DataTable _tbl = new DataTable();

        SqlDataReader dr_1;
        
        public frmFarmSearch()
        {
            InitializeComponent();
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_Help = f_co_user.Get_USER();

            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_Help;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_Help = f_om_farm_main_1.get_Farm_Main_4();

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_name";
            grd_Help1.DataSource = dt_Help;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sF_Date_1 = "";
            string sF_Date_2 = "";
            string sFlag = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            if (pop_Cust_ID.Text != "")
            {
                sFlag = "CUSTOMER";
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
                chk_F_Check.Checked = false;
                dtm_F_Date_1.Text = "";
                dtm_F_Date_2.Text = "";
            }

            if (pop_FM_Sales.Text != "")
            {
                sFlag = "SALES";
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
                chk_F_Check.Checked = false;
                dtm_F_Date_1.Text = "";
                dtm_F_Date_2.Text = "";
            }

            if (chk_F_Check.Checked == true && dtm_F_Date_1.Text.Replace("-", "").Replace("_", "") != "")
            {
                sFlag = "DATE";
                sF_Date_1 = dtm_F_Date_1.Text.Replace("-", "");
                sF_Date_2 = dtm_F_Date_2.Text.Replace("-", "");
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
            }

            if (sFlag == "CUSTOMER") dr_1 = f_om_farm_main_1.get_Farm_Main_1(pop_Cust_ID.Text.Trim());
            if (sFlag == "SALES") dr_1 = f_om_farm_main_1.get_Farm_Main_2(pop_FM_Sales.Text.Trim());
            if (sFlag == "DATE") dr_1 = f_om_farm_main_1.get_Farm_Main_3(sF_Date_1, sF_Date_2);
            if (sFlag == "") { dr_1 = f_om_farm_main_1.get_Farm_Main_1(); chk_F_Check.Checked = false; dtm_F_Date_1.Text = ""; dtm_F_Date_2.Text = ""; }

            dt_Grid.Clear();
            dt_Grid.Load(dr_1);
            dr_1.Close();

            grd_List.DataSource = null; Application.DoEvents();
            grd_List.DataSource = dt_Grid;

            //=====
            if (chk_Process_Status.Checked == true)
            {
                grd_List_View.Columns["process_status"].GroupIndex = 1;
                grd_List_View.ClearSorting();
                grd_List_View.Columns["process_status"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
                grd_List_View.OptionsView.ShowGroupPanel = true;
            }
            else
            {
                grd_List_View.Columns["process_status"].GroupIndex = -1;
                grd_List_View.ClearSorting();
                grd_List_View.OptionsView.ShowGroupPanel = false;
            }

            //=====
            grd_List_View.RefreshData(); Application.DoEvents();
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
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
            dr_1 = f_om_farm_main_1.get_Farm_Main_1(pop_Cust_ID.Text.Trim());

            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Cust_Name.Text = dr_1["CUST_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer(Farmming Database) Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
            }
            dr_1.Close();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text, string sArg_Key)
        {
            //=====
            DataRow[] dr_Imsi = dt_Help.Select(sArg_SQL_Text + " '%" + sArg_Key + "%' ");
            if (dr_Imsi.Length > 0)
            {
                DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                grd_Help1.DataSource = dt_Imsi;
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
                case "[ SALES USER CODE ]": { pop_FM_Sales.Text = sCode; break; }
                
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
            
            //=====
            dt_Help.Dispose();
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_Sales.Properties.PopupControl = pop_Help1;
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
            dr_1 = f_co_user.get_USER_SALESMAN(pop_FM_Sales.Text.Trim());

            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FM_Sales_Name.Text = dr_1["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_Sales.Text = "";
                txt_FM_Sales_Name.Text = "";
            }
            dr_1.Close();
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCust_ID, sCust_Name;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sCust_ID = grd_List_View.GetRowCellValue(rowHandle, "cust_id").ToString();
                sCust_Name = grd_List_View.GetRowCellValue(rowHandle, "cust_name").ToString();

                //=====
                if (_frmFarmInput == null) _frmFarmInput = new frmFarmInput();
                if (_frmFarmInput.IsDisposed == true) _frmFarmInput = new frmFarmInput();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(_frmFarmInput.GetType(), frmMain._Main_Frm))
                    {
                        _frmFarmInput = new frmFarmInput();
                        _frmFarmInput.MdiParent = this.MdiParent;
                        _frmFarmInput.Show();
                        _frmFarmInput.pop_Cust_ID.Text = sCust_ID;
                        _frmFarmInput.txt_Cust_Name.Text = sCust_Name;

                        _frmFarmInput.cmd_Search_Click(null, null);
                    }
                    else
                    {
                        _frmFarmInput.MdiParent = this.MdiParent;
                        _frmFarmInput.Show();
                        _frmFarmInput.pop_Cust_ID.Text = sCust_ID;
                        _frmFarmInput.txt_Cust_Name.Text = sCust_Name;

                        _frmFarmInput.cmd_Search_Click(null, null);
                    }
                }
                else
                {
                    frmFarmInput _frm = new frmFarmInput();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();
                    _frm.pop_Cust_ID.Text = sCust_ID;
                    _frm.txt_Cust_Name.Text = sCust_Name;

                    _frm.cmd_Search_Click(null, null);
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);
            }
        }

        private void chk_F_Check_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_F_Check.Checked == true)
                dtm_F_Date_1.Focus();
            else
            {
                dtm_F_Date_1.Text = "";
                dtm_F_Date_2.Text = "";
            }
        }

        
        private void cmd_Excel_Download_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Farmming" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        private void VerifyFileProduced(string fileName, string TypeFile)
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

    }
}