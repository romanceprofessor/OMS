using System;
using System.Data;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using DevExpress.XtraReports.UI;
using System.IO;

using F_LOGIS_CODE.SQL;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmRate_CarGo_Search : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmRateInput _frmRateInput = null;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();

        public frmRate_CarGo_Search()
        {
            InitializeComponent();
        }

        private void cmd_FCL_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sFCL_Currenct_DT;
            string sPOL_ID, sPOD_ID;
            string sExp_CHK;

            //=====
            if (DT_Current1.Text == "") return;

            //=====
            sFCL_Currenct_DT = DT_Current1.Text.Replace("-", "");
            sPOL_ID = pop_POL_ID.Text.Trim();
            sPOD_ID = pop_POD_ID.Text.Trim();

            //=====
            grd_List.DataSource = null;
            grd_List_View.RefreshData(); Application.DoEvents();

            //=====
            if (chk_Exp.Checked == true)
                sExp_CHK = "EXP_CHECK";
            else
                sExp_CHK = "";

            if (sPOL_ID != "" && sPOD_ID == "") dt_1 = f_om_rate.search_Rate_FCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "POL", sExp_CHK);
            if (sPOL_ID == "" && sPOD_ID != "") dt_1 = f_om_rate.search_Rate_FCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "POD", sExp_CHK);
            if (sPOL_ID != "" && sPOD_ID != "") dt_1 = f_om_rate.search_Rate_FCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "ALL", sExp_CHK);
            if (sPOL_ID == "" && sPOD_ID == "") dt_1 = f_om_rate.search_Rate_FCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "DATE", sExp_CHK);

            grd_List.DataSource = dt_1;
            grd_List_View.RefreshData();
            //dt_1.Dispose();
        }

        private void cmd_LCL_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sFCL_Currenct_DT;
            string sPOL_ID, sPOD_ID;
            string sExp_CHK;

            //=====
            if (DT_Current2.Text == "") return;

            //=====
            sFCL_Currenct_DT = DT_Current2.Text.Replace("-", "");
            sPOL_ID = pop_POL_ID2.Text.Trim();
            sPOD_ID = pop_POD_ID2.Text.Trim();

            //=====
            if (chk_Exp2.Checked == true)
                sExp_CHK = "EXP_CHECK";
            else
                sExp_CHK = "";

            if (sPOL_ID != "" && sPOD_ID == "") dt_2 = f_om_rate.search_Rate_LCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "POL", sExp_CHK);
            if (sPOL_ID == "" && sPOD_ID != "") dt_2 = f_om_rate.search_Rate_LCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "POD", sExp_CHK);
            if (sPOL_ID != "" && sPOD_ID != "") dt_2 = f_om_rate.search_Rate_LCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "ALL", sExp_CHK);
            if (sPOL_ID == "" && sPOD_ID == "") dt_2 = f_om_rate.search_Rate_LCL(sFCL_Currenct_DT, sPOL_ID, sPOD_ID, "DATE", sExp_CHK);

            grd_List2.DataSource = dt_2;
            grd_List_View2.RefreshData();
            dt_2.Dispose();
        }

        private void grd_List2_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View2.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View2.GetRowCellValue(rowHandle, "rate_number").ToString();

                frmRateInput frm = new frmRateInput();
                //frm.txt_Rate_Number.Text = sB_REF_No.Trim();
                frm.MdiParent = this.MdiParent;
                frm.Show();
                frm.Rate_Search_LCL(sB_REF_No.Trim());
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(rowHandle, "rate_number").ToString();

                //=====
                if (_frmRateInput == null) _frmRateInput = new frmRateInput();
                if (_frmRateInput.IsDisposed == true) _frmRateInput = new frmRateInput();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(_frmRateInput.GetType(), frmMain._Main_Frm))
                    {
                        _frmRateInput = new frmRateInput();
                        _frmRateInput.MdiParent = this.MdiParent;
                        _frmRateInput.Show();
                        _frmRateInput.txt_Rate_Number.Text = sB_REF_No.Trim();
                        _frmRateInput.Rate_Search_FCL(sB_REF_No.Trim());
                    }
                    else
                    {
                        _frmRateInput.MdiParent = this.MdiParent;
                        _frmRateInput.Show();
                        _frmRateInput.txt_Rate_Number.Text = sB_REF_No.Trim();
                        _frmRateInput.Rate_Search_FCL(sB_REF_No.Trim());
                    }
                }
                else
                {
                    frmRateInput frm = new frmRateInput();
                    frm.MdiParent = this.MdiParent;
                    frm.Show();
                    frm.txt_Rate_Number.Text = sB_REF_No.Trim();
                    frm.Rate_Search_FCL(sB_REF_No.Trim());
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_FCL_Close_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_LCL_Close(object sender, EventArgs e)
        {
            this.Close();
        }

        private void pop_POL_ID_Enter(object sender, EventArgs e)
        {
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
                    //pop_POD.Focus();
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
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_ID_KeyDown(object sender, KeyEventArgs e)
        {
            string sArea_ID = null;
            string sNation_ID = null;
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POD_ID.Text == "")
                {
                    txt_POD_Name.Text = "";
                    //pop_Carr.Focus();
                    return;
                }

                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID.Text.Trim());

                if (dt_1.Rows.Count > 0)
                {
                    txt_POD_Name.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    sArea_ID = dt_1.Rows[0]["AREA_ID"].ToString();
                    sNation_ID = dt_1.Rows[0]["NATION_ID"].ToString();
                }
            }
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
                case "[ POL SEA PORT CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE  ]": { pop_POL_ID2.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD_ID.Text = sCode; break; }
                case "[ POD SEA PORT CODE  ]": { pop_POD_ID2.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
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
                    case "[ POL SEA PORT CODE  ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POD SEA PORT CODE  ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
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

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_POL_ID.ClosePopup();
            pop_POD_ID.ClosePopup();
            pop_POL_ID2.ClosePopup();
            pop_POD_ID2.ClosePopup();
            //=====
            dt_1.Dispose();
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

        private void pop_POL_ID2_Enter(object sender, EventArgs e)
        {
            pop_POL_ID2.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_ID2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POL_ID2.Text == "")
                {
                    pop_POL_ID2.Focus();
                    txt_POL_Name2.Text = "";
                    return;
                }


                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL_ID2.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL_Name2.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POL_Name2.Text = "";
                    pop_POL_ID2.Text = "";
                    pop_POL_ID2.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_POL_ID2_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE  ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD_ID2_Enter(object sender, EventArgs e)
        {
            pop_POD_ID2.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_ID2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_POD_ID2.Text == "")
                {
                    pop_POD_ID2.Focus();
                    txt_POD_Name2.Text = "";
                    return;
                }


                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD_ID2.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD_Name2.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    //pop_POD.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_POD_Name2.Text = "";
                    pop_POD_ID2.Text = "";
                    pop_POD_ID2.Focus();
                }
                dt_1.Dispose();
            }
        }

        private void pop_POD_ID2_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD SEA PORT CODE  ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Rate_FCL" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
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

        private void cmd_Excel2_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Rate_LCL" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View2.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }

        private void frmRate_CarGo_Search_Load(object sender, EventArgs e)
        {
            //=====
            DT_Current1.DateTime = DateTime.Now;
            DT_Current2.DateTime = DateTime.Now;

            cmd_LCL_Search_Click(null, null);
            cmd_FCL_Search_Click(null, null);

            xtraTabControl1.SelectedTabPage = xtraTabPage1;
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //string sFCL_Currenct_DT = DT_Current1.Text.Replace("-", "");
            //Rate_FCL ds = new Rate_FCL();
            //new f_om_fcl_rateAdapter().FillBy(ds.f_om_fcl_rate, "USLAX");

            Report.Rate_FCL R_FCL = new Report.Rate_FCL();
            //test.DataSource = ds;
            R_FCL.GridControl = grd_List;
            ReportPrintTool printTool = new ReportPrintTool(R_FCL);
           
            printTool.ShowPreviewDialog();
            
        }

        private void cmd_Print2_Click(object sender, EventArgs e)
        {
            Report.Rate_LCL R_LCL = new Report.Rate_LCL();
            R_LCL.GridControl = grd_List2;
            ReportPrintTool printTool = new ReportPrintTool(R_LCL);
            printTool.ShowPreviewDialog();
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;
            
            //=====
            if (e.Column.FieldName == "input_date" || e.Column.FieldName == "exp_start_dt" || e.Column.FieldName == "exp_end_dt")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "")
                {
                    if (sTemp.Length >= 8)
                        e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
                }
            }

            if (e.Column.FieldName == "cntr_20ft" || e.Column.FieldName == "cntr_40ft" || e.Column.FieldName == "cntr_40hc")
            {
                if (sTemp == null) sTemp = e.DisplayText.Trim();
                if (sTemp == ".") sTemp = e.DisplayText.Trim().Replace(".", "");
                if (sTemp != "") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }

            // 2016 - 07 - 14 김도연 컨테이너 타입 추가
            if (e.Column.FieldName == "cntr_type")
            {
                //=====
                string sCntr_Type = null;

                sCntr_Type = e.DisplayText.Trim();

                switch ( sCntr_Type )
                {
                    case "R":
                        e.DisplayText = "DRY";
                        break;
                    case "G":
                        e.DisplayText = "RF";
                        break;
                }
            }
        }

        private void grd_List_View2_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "exp_end_dt")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "") e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
            }

            if (e.Column.FieldName == "freight_charge" || e.Column.FieldName == "inland_charge")
            {
                if (sTemp == null) sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        

    }
}