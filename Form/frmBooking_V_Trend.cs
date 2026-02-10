using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;

namespace OMS.Form
{
    public partial class frmBooking_V_Trend : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;

        public frmBooking_V_Trend()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable(); 
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("M1_CNT", typeof(string));
            _tbl.Columns.Add("M1_P", typeof(string));
            _tbl.Columns.Add("M2_CNT", typeof(string));
            _tbl.Columns.Add("M2_P", typeof(string));
            _tbl.Columns.Add("M3_CNT", typeof(string));
            _tbl.Columns.Add("M3_P", typeof(string));
            _tbl.Columns.Add("M4_CNT", typeof(string));
            _tbl.Columns.Add("M4_P", typeof(string));
            _tbl.Columns.Add("M5_CNT", typeof(string));
            _tbl.Columns.Add("M5_P", typeof(string));
            _tbl.Columns.Add("M6_CNT", typeof(string));
            _tbl.Columns.Add("M6_P", typeof(string));
            _tbl.Columns.Add("M7_CNT", typeof(string));
            _tbl.Columns.Add("M7_P", typeof(string));
            _tbl.Columns.Add("M8_CNT", typeof(string));
            _tbl.Columns.Add("M8_P", typeof(string));
            _tbl.Columns.Add("M9_CNT", typeof(string));
            _tbl.Columns.Add("M9_P", typeof(string));
            _tbl.Columns.Add("M10_CNT", typeof(string));
            _tbl.Columns.Add("M10_P", typeof(string));
            _tbl.Columns.Add("M11_CNT", typeof(string));
            _tbl.Columns.Add("M11_P", typeof(string));
            _tbl.Columns.Add("M12_CNT", typeof(string));
            _tbl.Columns.Add("M12_P", typeof(string));
            
            _tbl.Columns.Add("Count_SubTotal", typeof(int));
            _tbl.Columns.Add("Profit_SubTotal", typeof(int));
           
            return _tbl;
        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER_1(" '25' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CS PIC USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            string sCUST_ID = null;
            string sCUST_Name = null;
            string sBooking_Date = null;
            string sBooking_Count = null;
            string sProfit = null;

            //=====
            if (cbo_Date.Text.Trim() == "")
            {
                XtraMessageBox.Show("Search Booking Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cbo_Date.Focus();
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents(); Application.DoEvents();

            GridClear();
            grd_List_View.Columns["sub_Total_P"].SortOrder = DevExpress.Data.ColumnSortOrder.None;
            Application.DoEvents();

            //===== 고객 ID 및 이름 표시
            dr_1 = f_om_booking.get_Booking_CUST_Group_YYYY(cbo_Date.Text.Trim().Substring(0, 4), pop_FM_CS.Text.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sCUST_ID = dr_1["cust_id"].ToString().Trim();
                    sCUST_Name = dr_1["cust_name"].ToString().Trim();
                    //=====
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "cust_id", sCUST_ID);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", sCUST_Name);
                }
            }
            dr_1.Close();
            grd_List_View.RefreshData();
            Application.DoEvents();

            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_View.GetRowHandle(i);
                sCUST_ID = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns[0]).ToString();

                for (int y = 1; y <= 12; y++)
                {
                    dr_2 = f_om_booking.get_Booking_CUST_Date_Count_YYYY(sCUST_ID, "2016" + y.ToString("00"), pop_FM_CS.Text.Trim());
                    if (dr_2.HasRows)
                    {
                        //=====
                        dr_2.Read();

                        sBooking_Date = dr_2[0].ToString().Trim();
                        sBooking_Count = dr_2[1].ToString().Trim();

                        sProfit = dr_2[2].ToString().Trim();
                        if (sProfit == "" || sProfit == null) sProfit = "0";

                        switch(y)
                        {
                            case 1: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M1_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M1_P"], sProfit); break;
                            case 2: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M2_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M2_P"], sProfit); break;
                            case 3: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M3_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M3_P"], sProfit); break;
                            case 4: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M4_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M4_P"], sProfit); break;
                            case 5: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M5_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M5_P"], sProfit); break;
                            case 6: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M6_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M6_P"], sProfit); break;
                            case 7: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M7_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M7_P"], sProfit); break;
                            case 8: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M8_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M8_P"], sProfit); break;
                            case 9: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M9_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M9_P"], sProfit); break;
                            case 10: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M10_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M10_P"], sProfit); break;
                            case 11: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M11_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M11_P"], sProfit); break;
                            case 12: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M12_CNT"], sBooking_Count); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M12_P"], sProfit); break;
                        }
                    }
                    else
                    {
                        switch (y)
                        {
                            case 1: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M1_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M1_P"], "0"); break;
                            case 2: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M2_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M2_P"], "0"); break;
                            case 3: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M3_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M3_P"], "0"); break;
                            case 4: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M4_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M4_P"], "0"); break;
                            case 5: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M5_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M5_P"], "0"); break;
                            case 6: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M6_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M6_P"], "0"); break;
                            case 7: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M7_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M7_P"], "0"); break;
                            case 8: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M8_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M8_P"], "0"); break;
                            case 9: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M9_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M9_P"], "0"); break;
                            case 10: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M10_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M10_P"], "0"); break;
                            case 11: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M11_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M11_P"], "0"); break;
                            case 12: grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M12_CNT"], "0"); grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["M12_P"], "0"); break;
                        }
                    }
                    dr_2.Close();
                }
      
            }
            grd_List_View.RefreshData();
            Application.DoEvents();

            //===== 고객 Sub Total Sort
            grd_List_View.Columns["sub_Total_P"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            grd_List_View.RefreshData();
            Application.DoEvents();

            //=====
            SplashScreenManager.CloseForm(false); Application.DoEvents();
            Cursor.Current = Cursors.Default;
        }

        private void GridClear()
        {
            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;
        }

        private void frmBooking_V_Trend_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Date.Text = DateTime.Now.ToString("yyyy");

            //=====
            if (Common.comVarUserDEPT == "CS팀") pop_FM_CS.Text = Common.comVarUserID;
        }

        private void grd_List_View_CustomDrawRowIndicator(object sender, DevExpress.XtraGrid.Views.Grid.RowIndicatorCustomDrawEventArgs e)
        {
            //=====
            if (sender == null || grd_List_View.RowCount <= 0) return;

            if (e.Info.IsRowIndicator)
            {
                e.Info.DisplayText = (e.RowHandle + 1).ToString();
            } 
        }

        private void pop_FM_CS_Enter(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.Properties.PopupControl = pop_Help1;
        }

        private void pop_FM_CS_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_FM_CS.Text.Trim() == "")
            {
                txt_FM_CS_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_user.Get_USER(pop_FM_CS.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_FM_CS_Name.Text = dt_1.Rows[0]["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_FM_CS.Text = "";
                txt_FM_CS_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_FM_CS.ClosePopup();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CS PIC USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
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
                case "[ CS PIC USER CODE ]": { pop_FM_CS.Text = sCode; break; }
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

        private void cmd_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";

            if (pop_FM_CS.Text != "")
                dlg.FileName = "V_Trand_" + cbo_Date.Text + "_" + pop_FM_CS.Text + DateTime.Now.ToString("_hhmmss");
            else
                dlg.FileName = "V_Trand_" + cbo_Date.Text + DateTime.Now.ToString("_hhmmss");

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