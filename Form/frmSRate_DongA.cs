using System;
using System.Data;
using System.Data.SqlClient;

using System.Windows.Forms;

using DevExpress.XtraEditors;

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmSRate_DongA : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_1 = new DataTable();

        public frmSRate_DongA()
        {
            //=====
            InitializeComponent();

            //=====
            grd_List.DataSource = CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("s_date", typeof(string));
            _tbl.Columns.Add("pol_code", typeof(string));
            _tbl.Columns.Add("pol_name", typeof(string));
            _tbl.Columns.Add("pod_code", typeof(string));
            _tbl.Columns.Add("pod_name", typeof(string));
            _tbl.Columns.Add("20ft", typeof(string));
            _tbl.Columns.Add("40ft", typeof(string));
            _tbl.Columns.Add("hq", typeof(string));

            return _tbl;
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE 2 ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL_ID.Properties.PopupControl = pop_Help1;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void pop_POL_ID_Leave(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1;

            //=====
            txt_POL_Name.Text = "";

            if (pop_POL_ID.Text.Trim() != "")
            {
                dr_1 = f_co_sea_port.get_SEA_Port_1(pop_POL_ID.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    txt_POL_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
                }
                else
                {
                    XtraMessageBox.Show("Code Not Found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POL_ID.Focus();
                }
                dr_1.Close();
            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL SEA PORT CODE 2 ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }

                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
            }
        }

        private void pop_POD_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_ID_Leave(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_1;

            //=====
            txt_POD_Name.Text = "";

            if (pop_POD_ID.Text.Trim() != "")
            {
                dr_1 = f_co_sea_port.get_SEA_Port_1(pop_POD_ID.Text.Trim());
                if (dr_1.HasRows)
                {
                    dr_1.Read();
                    txt_POD_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
                }
                else
                {
                    XtraMessageBox.Show("Code Not Found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POD_ID.Focus();
                }
                dr_1.Close();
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
                case "[ POL SEA PORT CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE 2 ]": { pop_POD_ID.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Row_Add_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle = 0;
            string sDay, sG_POD_Code, sG_POL_Code, sModi_Check, s20ft = "0", s40ft = "0", sHQ = "0";

            //=====
            if (txt_Year_MM.Text.Trim().Replace("_", "").Replace("-", "").Trim() == "")
            {
                XtraMessageBox.Show("Salling Rate Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (pop_POL_ID.Text.Trim() == "" || pop_POD_ID.Text.Trim() == "")
                return;
            
            //=====
            if (rad_1.Checked == true)
                sDay = "-01";
            else
                sDay = "-16";

            //=====
            sModi_Check = "";
            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                sG_POL_Code = grd_List_View.GetRowCellDisplayText(i, "pol_code");
                sG_POD_Code = grd_List_View.GetRowCellDisplayText(i, "pod_code");

                if ((pop_POL_ID.Text.Trim() == sG_POL_Code) && (pop_POD_ID.Text.Trim() == sG_POD_Code))
                {
                    iRowHandle = i;
                    sModi_Check = "Modi";
                    break;
                }
            }

            if (sModi_Check == "")
            {
                grd_List_View.AddNewRow();
                iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
            }

            //=====
            grd_List_View.SetRowCellValue(iRowHandle, "s_date", txt_Year_MM.Text.Trim() + sDay);
            grd_List_View.SetRowCellValue(iRowHandle, "pol_code", pop_POL_ID.Text.Trim());
            grd_List_View.SetRowCellValue(iRowHandle, "pol_name", txt_POL_Name.Text.Trim());
            grd_List_View.SetRowCellValue(iRowHandle, "pod_code", pop_POD_ID.Text.Trim());
            grd_List_View.SetRowCellValue(iRowHandle, "pod_name", txt_POD_Name.Text.Trim());

            if (txt_20FT.Text.Trim() == "") 
                s20ft = "0";
            else
                s20ft = Common.convert_Number_Format(txt_20FT.Text.Trim());

            grd_List_View.SetRowCellValue(iRowHandle, "20ft", s20ft);

            if (txt_40FT.Text.Trim() == "") 
                s40ft = "0";
            else
                s40ft = Common.convert_Number_Format(txt_40FT.Text.Trim());

            grd_List_View.SetRowCellValue(iRowHandle, "40ft", s40ft);

            if (txt_Hq.Text.Trim() == "") 
                sHQ = "0";
            else
                sHQ = Common.convert_Number_Format(txt_Hq.Text.Trim());

            grd_List_View.SetRowCellValue(iRowHandle, "hq", sHQ);
            
            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = iRowHandle;

            //=====
            pop_POL_ID.Focus();
        }

        private void txt_20FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_40FT_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Hq_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void cmd_Row_Del_Click(object sender, EventArgs e)
        {
            //=====
            if (grd_List_View.FocusedRowHandle > -1)
                grd_List_View.DeleteRow(grd_List_View.FocusedRowHandle);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sDate;

            //=====
            sDate = txt_Year_MM.Text.Trim().Replace("_", "").Replace("-", "").Trim();

            //=====
            if (sDate == "")
            {
                XtraMessageBox.Show("Salling Rate Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_1.Checked == true)
                sDate = sDate + "01";
            else
                sDate = sDate + "16";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            controlClear();
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();

            //=====
            SqlDataReader dr_1;

            //=====
            dr_1 = f_om_donga_srate.get_OM_DongA_SRate(sDate);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "s_date", Common.convert_8_DateTime(dr_1["S_DATE"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "pol_code", dr_1["POL_CODE"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "pol_name", dr_1["POL_NAME"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "pod_code", dr_1["POD_CODE"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "pod_name", dr_1["POD_NAME"].ToString().Trim());

                    grd_List_View.SetRowCellValue(iRowHandle, "20ft", Common.convert_Number_Format(dr_1["C20"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "40ft", Common.convert_Number_Format(dr_1["C40"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "hq", Common.convert_Number_Format(dr_1["CHQ"].ToString().Trim()));
                }
            }
            dr_1.Close();
            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sDate, sG_POL_Code, sG_POL_Name, sG_POD_Code, sG_POD_Name, sG_20FT, sG_40FT, sG_HQ;

            //=====
            if (grd_List_View.RowCount == 0)
                return;

            //=====
            sDate = txt_Year_MM.Text.Trim().Replace("_", "").Replace("-", "").Trim();

            //=====
            if (sDate == "")
            {
                XtraMessageBox.Show("Salling Rate Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            if (rad_1.Checked == true)
                sDate = sDate + "01";
            else
                sDate = sDate + "16";

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //===== Delete
            sResult = f_om_donga_srate.delete_OM_DongA_SRate(sDate);

            //===== Save
            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                sG_POL_Code = grd_List_View.GetRowCellDisplayText(i, "pol_code");
                sG_POL_Name = grd_List_View.GetRowCellDisplayText(i, "pol_name");
                sG_POD_Code = grd_List_View.GetRowCellDisplayText(i, "pod_code");
                sG_POD_Name = grd_List_View.GetRowCellDisplayText(i, "pod_name");

                sG_20FT = grd_List_View.GetRowCellDisplayText(i, "20ft"); 
                if (sG_20FT == "") sG_20FT = "0";
                sG_20FT = sG_20FT.Replace(",", "");

                sG_40FT = grd_List_View.GetRowCellDisplayText(i, "40ft"); 
                if (sG_40FT == "") sG_40FT = "0";
                sG_40FT = sG_40FT.Replace(",", "");

                sG_HQ = grd_List_View.GetRowCellDisplayText(i, "hq"); 
                if (sG_HQ == "") sG_HQ = "0";
                sG_HQ = sG_HQ.Replace(",", "");

                sResult = f_om_donga_srate.save_OM_DongA_SRate(sDate, sG_POL_Code, sG_POL_Name, sG_POD_Code, sG_POD_Name, sG_20FT, sG_40FT, sG_HQ);  
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sDate;

            //=====
            if (grd_List_View.RowCount == 0)
                return;

            //=====
            sDate = txt_Year_MM.Text.Trim().Replace("_", "").Replace("-", "").Trim();

            //=====
            if (sDate == "")
            {
                XtraMessageBox.Show("Salling Rate Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            SqlDataReader dr_1;

            //=====
            if (rad_1.Checked == true)
                sDate = sDate + "01";
            else
                sDate = sDate + "16";

            //=====
            dr_1 = f_om_donga_srate.get_OM_DongA_SRate(sDate);
            if (dr_1.HasRows)
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete ?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    dr_1.Close();
                    return;
                }

                //===== Delete
                sResult = f_om_donga_srate.delete_OM_DongA_SRate(sDate);
            }
            else
            {
                XtraMessageBox.Show("Delete Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
            dr_1.Close();
            
            //=====
            cmd_Search_Click(null, null);
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;

            if (rowHandle >= 0)
            {
                //=====
                pop_POL_ID.Text = grd_List_View.GetRowCellValue(rowHandle, "pol_code").ToString();
                txt_POL_Name.Text = grd_List_View.GetRowCellValue(rowHandle, "pol_name").ToString();
                pop_POD_ID.Text = grd_List_View.GetRowCellValue(rowHandle, "pod_code").ToString();
                txt_POD_Name.Text = grd_List_View.GetRowCellValue(rowHandle, "pod_name").ToString();
                txt_20FT.Text = grd_List_View.GetRowCellValue(rowHandle, "20ft").ToString();
                txt_40FT.Text = grd_List_View.GetRowCellValue(rowHandle, "40ft").ToString();
                txt_Hq.Text = grd_List_View.GetRowCellValue(rowHandle, "hq").ToString();
            }
        }

        private void controlClear()
        {
            //=====
            pop_POL_ID.Text = "";
            txt_POL_Name.Text = "";
            pop_POD_ID.Text = "";
            txt_POD_Name.Text = "";
            txt_20FT.Text = "";
            txt_40FT.Text = "";
            txt_Hq.Text = "";
        }

        

        



    }
}