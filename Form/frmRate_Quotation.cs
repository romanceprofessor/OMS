using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

using F_LOGIS_CODE.SQL;
using OMS.SQL;
using DevExpress.XtraEditors;
using System.Drawing;
using F_LOGIS_CODE.CommonA;
using DevExpress.XtraReports.UI;

namespace OMS.Form
{
    public partial class frmRate_Quotation : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();
        DataTable _tbl_1 = new DataTable();
        DataTable _tbl_2 = new DataTable();

        SqlDataReader dr_1;

        private DataTable Create_Table_OF()
        {
            //=====
            _tbl_1.Columns.Add("seq", typeof(string));
            _tbl_1.Columns.Add("pol_pod", typeof(string));
            _tbl_1.Columns.Add("pol_code", typeof(string));
            _tbl_1.Columns.Add("pol_name", typeof(string));
            _tbl_1.Columns.Add("pod_code", typeof(string));
            _tbl_1.Columns.Add("pod_name", typeof(string));
            _tbl_1.Columns.Add("liner", typeof(string));
            _tbl_1.Columns.Add("o_20ft", typeof(string));
            _tbl_1.Columns.Add("o_40ft", typeof(string));
            _tbl_1.Columns.Add("o_40hc", typeof(string));
            _tbl_1.Columns.Add("b_20ft", typeof(string));
            _tbl_1.Columns.Add("b_40ft", typeof(string));
            _tbl_1.Columns.Add("b_40hc", typeof(string));
            _tbl_1.Columns.Add("s_20ft", typeof(string));
            _tbl_1.Columns.Add("s_40ft", typeof(string));
            _tbl_1.Columns.Add("s_40hc", typeof(string));
            _tbl_1.Columns.Add("remark", typeof(string));

            return _tbl_1;
        }

        private DataTable Create_Table_OT()
        {
            //=====
            _tbl_2.Columns.Add("seq", typeof(string));
            _tbl_2.Columns.Add("frt_code", typeof(string));
            _tbl_2.Columns.Add("frt_name", typeof(string));
            _tbl_2.Columns.Add("frt_disp_name", typeof(string));
            _tbl_2.Columns.Add("20ft", typeof(string));
            _tbl_2.Columns.Add("40ft", typeof(string));
            _tbl_2.Columns.Add("40hc", typeof(string));
            _tbl_2.Columns.Add("remark", typeof(string));

            return _tbl_2;
        }



        public frmRate_Quotation()
        {
            InitializeComponent();

            //=====
            grd_List_OF.DataSource = Create_Table_OF();
            grd_List_OT.DataSource = Create_Table_OT();
        }

        // Properties Popup
        private void pop_Cust_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("S");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Item_Code_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_item.get_Item();
            grd_Help1_View.Columns[0].FieldName = "item_id";
            grd_Help1_View.Columns[1].FieldName = "item_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ ITEM CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POL_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POL CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

        }

        private void pop_POD_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ POD CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Liner_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("L");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ LINER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_PIC_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_cust_1.get_CUST_1(pop_Cust_ID.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ PIC CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        // Enter
        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Item_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Item_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PIC_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC.Properties.PopupControl = pop_Help1;
        }

        // Leave
        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Cust_Name.Text = dt_1.Rows[0]["cust_ename"].ToString();
                //pop_Carr.Focus();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Cust_Name.Text = "";
                pop_Cust_ID.Text = "";
                pop_Cust_ID.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_Item_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Item_Code.Text == "")
            {
                txt_Item_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            dt_1 = f_co_item.get_Item(pop_Item_Code.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Item_Name.Text = dt_1.Rows[0]["item_name"].ToString();
                //pop_Carr.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Item_Name.Text = "";
                pop_Item_Code.Text = "";
                pop_Item_Code.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POL_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL_ID.Text == "")
            {
                txt_POL_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            dt_1 = f_co_sea_port.get_Full_SEA_Port(pop_POL_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_1.Rows[0]["port_name"].ToString();
                //pop_Carr.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Item_Name.Text = "";
                pop_POL_ID.Text = "";
                pop_POL_ID.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POD_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD_ID.Text == "")
            {
                txt_POD_Name.Text = "";
                //pop_Carr.Focus();
                return;
            }

            dt_1 = f_co_sea_port.get_Full_SEA_Port(pop_POD_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_POD_Name.Text = dt_1.Rows[0]["port_name"].ToString();
                //pop_Carr.Focus();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_POD_Name.Text = "";
                pop_POD_ID.Text = "";
                pop_POD_ID.Focus();
            }

            //=====
            if (pop_POL_ID.Text.Trim() != "" && pop_POD_ID.Text.Trim() == "") dt_2 = f_om_rate.search_Rate_FCL(pop_POL_ID.Text.Trim(), pop_POD_ID.Text.Trim(), "POL");
            if (pop_POL_ID.Text.Trim() == "" && pop_POD_ID.Text.Trim() != "") dt_2 = f_om_rate.search_Rate_FCL(pop_POL_ID.Text.Trim(), pop_POD_ID.Text.Trim(), "POD");
            if (pop_POL_ID.Text.Trim() != "" && pop_POD_ID.Text.Trim() != "") dt_2 = f_om_rate.search_Rate_FCL(pop_POL_ID.Text.Trim(), pop_POD_ID.Text.Trim(), "ALL");

            if (dt_2.Rows.Count > 0)
            {
                //=====
                panelControl2.Location = new Point(126, 200);
                panelControl2.Visible = true;
            }

            grd_List.DataSource = dt_2;
            grd_List_View.RefreshData();

            dt_1.Dispose();
            dt_2.Dispose();
        }

        private void pop_PIC_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_PIC.Text == "")
            {
                txt_PIC_Name.Text = "";
                return;
            }

            dt_1 = f_co_cust_1.get_CUST_1(pop_Cust_ID.Text.Trim(), pop_PIC.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                txt_PIC_Name.Text = dt_1.Rows[0]["pic_name"].ToString();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!  ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
            dt_1.Dispose();
        }

        //=====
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
            pop_Cust_ID.ClosePopup();
            pop_Item_Code.ClosePopup();
            pop_POL_ID.ClosePopup();
            pop_POD_ID.ClosePopup();
            pop_PIC.ClosePopup();

            //=====
            dt_1.Dispose();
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
                case "[ ITEM CODE ]": { pop_Item_Code.Text = sCode; break; }
                case "[ POL CODE ]": { pop_POL_ID.Text = sCode; break; }
                case "[ POD CODE ]": { pop_POD_ID.Text = sCode; break; }
                case "[ PIC CODE ]": { pop_PIC.Text = sCode; break; }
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
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ENAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POL CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POD CODE  ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ PIC CODE ]": { search_Code_Grid_View("PIC_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    default: { break; }
                }
            }
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            search_Quo();
        }

        public void search_Quo()
        {
            //=====
            string sStatus = "";

            //=====
            if (txt_Quotation_No.Text == "")
            {
                txt_Quotation_No.Focus();
                return;
            }

            //=====
            form_Clear(); Application.DoEvents();

            //=====
            dr_1 = f_sl_quotation.get_Quo(txt_Quotation_No.Text.Trim());

            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();

                pop_Cust_ID.Text = dr_1["cust_id"].ToString();
                txt_Cust_Name.Text = dr_1["cust_name"].ToString();
                pop_PIC.Text = dr_1["cust_pic_id"].ToString();
                txt_PIC_Name.Text = dr_1["cust_pic_name"].ToString();
                pop_Item_Code.Text = dr_1["item_id"].ToString();
                txt_Item_Name.Text = dr_1["item_name"].ToString();
                sStatus = dr_1["status"].ToString();
                txt_Subject.Text = dr_1["subject"].ToString();
                dtm_Exc.Text = dr_1["exc_date"].ToString();
                txt_Curr.Text = dr_1["curr"].ToString();
                txt_Exc_Rate.Text = dr_1["exc_rate"].ToString();
                mem_Feedback.Text = dr_1["feedback"].ToString();
                mem_Remark.Text = dr_1["remark"].ToString();
                dtm_Write.Text = dr_1["w_dt"].ToString();

                //=====
                switch (sStatus)
                {
                    case "F": cbo_Status.Text = "FILING"; break;
                    case "A": cbo_Status.Text = "APPROVE"; break;
                    case "P": cbo_Status.Text = "PENDING"; break;
                    case "R": cbo_Status.Text = "REJECT"; break;
                }

                //=====
                search_Quo_FRT();
                search_Quo_OT();
            }
            else
            {
                XtraMessageBox.Show("Rate Quotation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
            dr_1.Close();
        }

        public void search_Quo_FRT()
        {
            //=====
            int iRowHandle;
            string sPOL_POD, sPOL_Code, sPOL_Name, sPOD_Code, sPOD_Name, sLiner_Code;

            //=====
            //_tbl_1.Clear();
            //grd_List_OF.DataSource = null;
            //grd_List_OF.DataSource = _tbl_1;
            //Application.DoEvents();

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            dr_1 = f_sl_quotation_frt.get_Quo_FRT(txt_Quotation_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    grd_List_View_OF.AddNewRow();
                    iRowHandle = grd_List_View_OF.GetRowHandle(grd_List_View_OF.DataRowCount);

                    sPOL_Code = dr_1["pol_code"].ToString();
                    sPOL_Name = dr_1["pol_name"].ToString();
                    sPOD_Code = dr_1["pod_code"].ToString();
                    sPOD_Name = dr_1["pod_name"].ToString();
                    sLiner_Code = dr_1["liner_code"].ToString();

                    sPOL_POD = sPOL_Code + "-" + sPOD_Code;

                    grd_List_View_OF.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pol_pod", sPOL_POD);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pol_code", sPOL_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pol_name", sPOL_Name);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pod_code", sPOD_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pod_name", sPOD_Name);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "liner", sLiner_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "o_20ft", dr_1["o_20ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "o_40ft", dr_1["o_40ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "o_40hc", dr_1["o_40hc"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "b_20ft", dr_1["b_20ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "b_40ft", dr_1["b_40ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "b_40hc", dr_1["b_40hc"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_20ft", dr_1["s_20ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_40ft", dr_1["s_40ft"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_40hc", dr_1["s_40hc"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "remark", dr_1["remark"].ToString());
                }
            }

            dr_1.Close();

            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;

        }

        public void search_Quo_OT()
        {
            //=====
            int iRowHandle;
            string sOT_Code, sOT_Name, sOT_DISP_Name, sOT_20FT, sOT_40FT, sOT_40HC, sOT_Remark;

            //=====
            //_tbl_2.Clear();
            //grd_List_OT.DataSource = null;
            //grd_List_OT.DataSource = _tbl_2;
            //Application.DoEvents();

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            dr_1 = f_sl_quotation_dom_oth.get_Quo_Dom_OT(txt_Quotation_No.Text.Trim());

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    grd_List_View_OT.AddNewRow();
                    iRowHandle = grd_List_View_OT.GetRowHandle(grd_List_View_OT.DataRowCount);

                    sOT_Code = dr_1["frt_code"].ToString();
                    sOT_Name = dr_1["frt_name"].ToString();
                    sOT_DISP_Name = dr_1["frt_disp_name"].ToString();
                    sOT_20FT = dr_1["c_20ft"].ToString();
                    sOT_40FT = dr_1["c_40ft"].ToString();
                    sOT_40HC = dr_1["c_40hc"].ToString();
                    sOT_Remark = dr_1["remark"].ToString();

                    grd_List_View_OT.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_code", sOT_Code);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_name", sOT_Name);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_disp_name", sOT_DISP_Name);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "20ft", sOT_20FT);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "40ft", sOT_40FT);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "40hc", sOT_40HC);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "remark", sOT_Remark);
                }
            }

            dr_1.Close();

            grd_List_View_OT.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;
        }


        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            save_Quo();
        }

        public void save_Quo()
        {
            //=====
            string sResult, sQuotation_No;
            bool bChk = f_sl_quotation.check_Data(txt_Quotation_No.Text.Trim());

            //=====
            if (!bChk)
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sQuotation_No = f_co_set_no.getSetNo("QUOTATION");

                //=====
                sResult = f_sl_quotation.save_Quo(sQuotation_No.Trim(), this);
                save_Quo_OF(sQuotation_No.Trim());
                save_Quo_OT(sQuotation_No.Trim());
                txt_Quotation_No.Text = sQuotation_No.Trim();
                form_Clear(); search_Quo(); Application.DoEvents();
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sResult = f_sl_quotation.update_Quo(this);
                sResult = f_sl_quotation_frt.delete_Quo_FRT(txt_Quotation_No.Text.Trim());
                sResult = f_sl_quotation_dom_oth.delete_Quo_Dom_OT(txt_Quotation_No.Text.Trim());
                save_Quo_OF(txt_Quotation_No.Text.Trim());
                save_Quo_OT(txt_Quotation_No.Text.Trim());

                form_Clear(); search_Quo(); Application.DoEvents();
            }
        }

        public void save_Quo_OF(string sArg_Quo_No)
        {
            //=====
            string sSeq = null, sPOL_Code = null;
            string sPOL_Name = null, sPOD_Code = null;
            string sPOD_Name = null, sLiner_Code = null;
            string sO_20FT = null, sO_40FT = null, sO_40HC = null;
            string sB_20FT = null, sB_40FT = null, sB_40HC = null;
            string sS_20FT = null, sS_40FT = null, sS_40HC = null;
            string sRemark = null;

            string sResult = null;

            for (int i = 0; i <= grd_List_View_OF.DataRowCount - 1; i++)
            {
                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["seq"]) != null)
                    sSeq = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_code"]) != null)
                    sPOL_Code = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_code"]).ToString().Trim();
                else
                    sPOL_Code = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_name"]) != null)
                    sPOL_Name = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_name"]).ToString().Trim();
                else
                    sPOL_Name = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pod_code"]) != null)
                    sPOD_Code = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pod_code"]).ToString().Trim();
                else
                    sPOD_Code = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pod_name"]) != null)
                    sPOD_Name = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pod_name"]).ToString().Trim();
                else
                    sPOD_Name = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["liner"]) != null)
                    sLiner_Code = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["liner"]).ToString().Trim();
                else
                    sLiner_Code = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_20ft"]) != null)
                    sO_20FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_20ft"]).ToString().Trim();
                else
                    sO_20FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_40ft"]) != null)
                    sO_40FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_40ft"]).ToString().Trim();
                else
                    sO_40FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_40hc"]) != null)
                    sO_40HC = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_40hc"]).ToString().Trim();
                else
                    sO_40HC = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_20ft"]) != null)
                    sB_20FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_20ft"]).ToString().Trim();
                else
                    sB_20FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_40ft"]) != null)
                    sB_40FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_40ft"]).ToString().Trim();
                else
                    sB_40FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_40hc"]) != null)
                    sB_40HC = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["b_40hc"]).ToString().Trim();
                else
                    sB_40HC = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_20ft"]) != null)
                    sS_20FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_20ft"]).ToString().Trim();
                else
                    sS_20FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40ft"]) != null)
                    sS_40FT = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40ft"]).ToString().Trim();
                else
                    sS_40FT = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40hc"]) != null)
                    sS_40HC = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40hc"]).ToString().Trim();
                else
                    sS_40HC = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["remark"]) != null)
                    sRemark = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["remark"]).ToString().Trim();
                else
                    sRemark = "";


                sResult = f_sl_quotation_frt.save_Quo_FRT(sArg_Quo_No, sSeq, sPOL_Code, sPOL_Name, sPOD_Code, sPOD_Name, sLiner_Code,
                                                          sO_20FT, sO_40FT, sO_40HC, sB_20FT, sB_40FT, sB_40HC, sS_20FT, sS_40FT, sS_40HC, sRemark);
            }
        }

        public void save_Quo_OT(string sArg_Quo_No)
        {
            //=====
            string sSeq = null, sOT_Code = null, sOT_Name = null, sOT_DISP_Name = null;
            string s20FT = null, s40FT = null, s40HC = null;
            string sRemark = null;

            string sResult = null;

            for (int i = 0; i <= grd_List_View_OT.DataRowCount - 1; i++)
            {
                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["seq"]) != null)
                    sSeq = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_code"]) != null)
                    sOT_Code = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_code"]).ToString().Trim();
                else
                    sOT_Code = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_name"]) != null)
                    sOT_Name = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_name"]).ToString().Trim();
                else
                    sOT_Name = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_disp_name"]) != null)
                    sOT_DISP_Name = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_disp_name"]).ToString().Trim();
                else
                    sOT_DISP_Name = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["20ft"]) != null)
                    s20FT = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["20ft"]).ToString().Trim();
                else
                    s20FT = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["40ft"]) != null)
                    s40FT = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["40ft"]).ToString().Trim();
                else
                    s40FT = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["40hc"]) != null)
                    s40HC = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["40hc"]).ToString().Trim();
                else
                    s40HC = "";

                if (grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["remark"]) != null)
                    sRemark = grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["remark"]).ToString().Trim();
                else
                    sRemark = "";

                sResult = f_sl_quotation_dom_oth.save_Quo_Dom_OT(sArg_Quo_No, sSeq, sOT_Code, sOT_Name, sOT_DISP_Name, s20FT, s40FT, s40HC, sRemark);
            }
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            delete_Quo();
        }

        public void delete_Quo()
        {
            //=====
            string sResult;

            //=====
            if (txt_Quotation_No.Text == "")
            {
                txt_Quotation_No.Focus();
                return;
            }
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete ?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            sResult = f_sl_quotation.delete_Quo(txt_Quotation_No.Text.Trim());
            sResult = f_sl_quotation_frt.delete_Quo_FRT(txt_Quotation_No.Text.Trim());
            form_Clear(); Application.DoEvents();
        }

        private void form_Clear()
        {
            //=====
            pop_Cust_ID.Text = ""; txt_Cust_Name.Text = ""; pop_Item_Code.Text = "";
            txt_Item_Name.Text = ""; pop_POL_ID.Text = ""; txt_POL_Name.Text = "";
            pop_POD_ID.Text = ""; txt_POD_Name.Text = "";
            dtm_Exc.Text = ""; dtm_Write.Text = ""; txt_Curr.Text = "";
            txt_Exc_Rate.Text = ""; cbo_Status.Text = ""; txt_Subject.Text = "";
            mem_Feedback.Text = ""; mem_Remark.Text = "";
            pop_PIC.Text = ""; txt_PIC_Name.Text = "";

            //=====
            _tbl_1.Clear();
            grd_List_OF.DataSource = null;
            grd_List_OF.DataSource = _tbl_1;

            _tbl_2.Clear();
            grd_List_OT.DataSource = null;
            grd_List_OT.DataSource = _tbl_2;

            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();

            grd_List_OT.RefreshDataSource();
            grd_List_View_OT.RefreshData();
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            panelControl2.Visible = false;
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sLiner_Code, sPOL, sPOD;
            string sB20FT = null, sB40FT = null, sB40HC = null;
            string sSeq = null;
            int iRowHandle_1, iRowHandle_2;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            sPOL = pop_POL_ID.Text.Trim();
            sPOD = pop_POD_ID.Text.Trim();

            iRowHandle_1 = grd_List_View.FocusedRowHandle;

            if (iRowHandle_1 >= 0)
            {
                if (!grd_List_View.IsEmpty)
                {
                    //======
                    sLiner_Code = grd_List_View.GetRowCellValue(iRowHandle_1, "liner_id").ToString();
                    sB20FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_20ft").ToString();
                    sB40FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40ft").ToString();
                    sB40HC = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40hc").ToString();

                    sSeq = (grd_List_View_OF.DataRowCount + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("0");

                    grd_List_View_OF.AddNewRow();

                    iRowHandle_2 = grd_List_View_OF.GetRowHandle(grd_List_View_OF.DataRowCount);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "seq", sSeq);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_pod", sPOL + "-" + sPOD);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_code", sPOL);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_name", txt_POL_Name.Text.Trim());
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_code", sPOD);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_name", txt_POD_Name.Text.Trim());
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "liner", sLiner_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "o_20ft", sB20FT);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "o_40ft", sB40FT);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "o_40hc", sB40HC);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "b_20ft", sB20FT);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "b_40ft", sB40FT);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "b_40hc", sB40HC);
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_20ft", "");
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_40ft", "");
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_40hc", "");
                    grd_List_View_OF.SetRowCellValue(iRowHandle_2, "remark", "");
                }
            }

            //=====
            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();
            Application.DoEvents();

            //===== Clear
            pop_POL_ID.Text = ""; txt_POL_Name.Text = "";
            pop_POD_ID.Text = ""; txt_POD_Name.Text = "";

            Cursor.Current = Cursors.Default;

            panelControl2.Visible = false;
            dtm_Exc.Focus();
        }

        public void get_ExChange()
        {
            //=====
            if (dtm_Exc.Text == "")
                return;

            if (txt_Curr.Text == "")
                return;

            //=====
            dt_3 = f_co_exchange.get_Exchange(dtm_Exc.Text.Trim().Replace("-", ""), txt_Curr.Text.Trim(), 1);

            if (dt_3.Rows.Count > 0)
            {
                txt_Exc_Rate.Text = dt_3.Rows[0]["tt_mid"].ToString();
                txt_Exc_Unit.Text = dt_3.Rows[0]["ex_unit"].ToString();
            }
            dt_3.Dispose();
        }

        private void frmRate_Quotation_1_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Status.Text = "FILING";
            dtm_Exc.Text = Common.convert_8_DateTime(Common.comVarUserDate);
            dtm_Write.Text = Common.convert_8_DateTime(Common.comVarUserDate);

            dr_1 = f_sl_q_dom_oth.get_Quo_S_OT(0);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    cbo_OT_Name.Properties.Items.Add(dr_1["frt_name"].ToString());
                }
            }

            dr_1.Close();
        }

        private void cmd_OT_Basic_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq = null;

            dr_1 = f_sl_q_dom_oth.get_Quo_S_OT(1);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_List_View_OT.AddNewRow();
                    sSeq = (grd_List_View_OT.DataRowCount + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("0");
                    iRowHandle = grd_List_View_OT.GetRowHandle(grd_List_View_OT.DataRowCount);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "seq", sSeq);
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_code", dr_1["frt_code"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_name", dr_1["frt_name"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_disp_name", dr_1["frt_disp_name"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "20ft", dr_1["c_20ft"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "40ft", dr_1["c_40ft"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "40hc", dr_1["c_40hc"].ToString());
                    grd_List_View_OT.SetRowCellValue(iRowHandle, "remark", dr_1["remark"].ToString());
                }
            }
            dr_1.Close();

            grd_List_View_OT.RefreshData();

        }

        private void grd_List_View_OF_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "o_20ft" || e.Column.FieldName == "o_40ft" || e.Column.FieldName == "o_40hc" ||
                e.Column.FieldName == "b_20ft" || e.Column.FieldName == "b_40ft" || e.Column.FieldName == "b_40hc" ||
                e.Column.FieldName == "s_20ft" || e.Column.FieldName == "s_40ft" || e.Column.FieldName == "s_40hc")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_List_View_OT_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "20ft" || e.Column.FieldName == "40ft" || e.Column.FieldName == "40hc")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void cbo_OT_Name_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            dr_1 = dr_1 = f_sl_q_dom_oth.get_Quo_S_OT(0);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FRT_Code.Text = dr_1["frt_code"].ToString();
                txt_FRT_DISP.Text = dr_1["frt_disp_name"].ToString();
                txt_OT_20ft.Focus();
            }
            dr_1.Close();
        }

        private void cmd_OT_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq;

            sSeq = (grd_List_View_OT.DataRowCount + 1).ToString();
            sSeq = Int32.Parse(sSeq).ToString("0");

            grd_List_View_OT.AddNewRow();

            iRowHandle = grd_List_View_OT.GetRowHandle(grd_List_View_OT.DataRowCount);
            grd_List_View_OT.SetRowCellValue(iRowHandle, "seq", sSeq);
            grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_code", txt_FRT_Code.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_name", cbo_OT_Name.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "frt_disp_name", txt_FRT_DISP.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "20ft", txt_OT_20ft.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "40ft", txt_OT_40ft.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "40hc", txt_OT_40hc.Text.Trim());
            grd_List_View_OT.SetRowCellValue(iRowHandle, "remark", txt_OT_Remark.Text.Trim());

            // Clear
            txt_FRT_Code.Text = "";
            cbo_OT_Name.Text = "";
            txt_FRT_DISP.Text = "";
            txt_OT_20ft.Text = "";
            txt_OT_40ft.Text = "";
            txt_OT_40hc.Text = "";
            txt_OT_Remark.Text = "";

            grd_List_OT.RefreshDataSource();
            grd_List_View_OT.RefreshData();
            Application.DoEvents();

            Cursor.Current = Cursors.Default;
        }

        private void cmd_OT_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_OT.DeleteRow(grd_List_View_OT.FocusedRowHandle);
        }

        private void txt_Curr_Leave(object sender, EventArgs e)
        {
            //=====
            get_ExChange();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //=====
            string sClass = "O/F +", sPOL, sOF_20FT;
            double dSum = 0.0;

            //=====
            Report.Quotation_FCL R_FCL = new Report.Quotation_FCL(_tbl_2);

            XRTableCell[][] xr_OF_Class_1 = {  new XRTableCell[] { R_FCL.xr_OF_Class_1, R_FCL.xr_OF_20FT_1, R_FCL.xr_OF_40FT_1, R_FCL.xr_OF_40HC_1, R_FCL.xr_OF_ETC_1} ,
                                              new XRTableCell[] {R_FCL.xr_OF_Class_2, R_FCL.xr_OF_20FT_2, R_FCL.xr_OF_40FT_2, R_FCL.xr_OF_40HC_2, R_FCL.xr_OF_ETC_2}};

            //=====
            R_FCL.xr_Customer.Text = txt_Cust_Name.Text.Trim() + "  " + txt_PIC_Name.Text.Trim();
            R_FCL.xr_User_Dept.Text = Common.comVarUserDEPT;
            R_FCL.xr_User_Name.Text = Common.comVarUser_K_Name;
            R_FCL.xr_Subject.Text = txt_Subject.Text.Trim();

            if (grd_List_View_OF.GetRowCellValue(0, grd_List_View_OF.Columns["pol_code"]) != null)
                sPOL = grd_List_View_OF.GetRowCellValue(0, grd_List_View_OF.Columns["pol_code"]).ToString().Trim();
            else
                sPOL = "";

            if (grd_List_View_OF.GetRowCellValue(0, grd_List_View_OF.Columns["s_20ft"]) != null)
                sOF_20FT = grd_List_View_OF.GetRowCellValue(0, grd_List_View_OF.Columns["s_20ft"]).ToString().Trim();
            else
                sOF_20FT = "";

            //=====
            for (int i = 0; i <= 2 - 1; i++)
            {
                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_pod"]) != null)
                    xr_OF_Class_1[i][0].Text = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["pol_pod"]).ToString().Trim();
                else
                    xr_OF_Class_1[i][0].Text = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_20ft"]) != null)
                    xr_OF_Class_1[i][1].Text = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_20ft"]).ToString().Trim();
                else
                    xr_OF_Class_1[i][1].Text = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40ft"]) != null)
                    xr_OF_Class_1[i][2].Text = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40ft"]).ToString().Trim();
                else
                    xr_OF_Class_1[i][2].Text = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40hc"]) != null)
                    xr_OF_Class_1[i][3].Text = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_40hc"]).ToString().Trim();
                else
                    xr_OF_Class_1[i][3].Text = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["remark"]) != null)
                    xr_OF_Class_1[i][4].Text = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["remark"]).ToString().Trim();
                else
                    xr_OF_Class_1[i][4].Text = "";
            }

            for (int i = 0; i <= grd_List_View_OT.DataRowCount - 1; i++)
            {
                if (i != grd_List_View_OT.DataRowCount - 1)
                    sClass += " " + grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_code"]).ToString().Trim() + " + ";
                else
                    sClass += " " + grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["frt_code"]).ToString().Trim();


                if (char.IsDigit(grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["20ft"]).ToString(), 0))
                {
                    dSum += double.Parse(grd_List_View_OT.GetRowCellValue(i, grd_List_View_OT.Columns["20ft"]).ToString());
                }
            }

            get_ExChange();

            R_FCL.xr_Ex_Change.Text = txt_Curr.Text.Trim() + " " + txt_Exc_Unit.Text.Trim() + "=" + txt_Exc_Rate.Text.Trim() + ")";

            dSum += double.Parse(sOF_20FT) * double.Parse(txt_Exc_Rate.Text.Trim());

            if (sPOL == "KRPUS") sPOL = "부산발";
            if (sPOL == "KRINC") sPOL = "인천발";

            R_FCL.xr_Rough_1.Text = "KRW" + " " + string.Format("{0:#,###.##}", dSum) + "  " + "(" + sPOL + "20FT 1EA일 때)";

            R_FCL.xr_Class_Sum.Text = sClass;

            R_FCL.xr_FM_PIC.Text = Common.comVarUser_K_Name;
            R_FCL.xr_FM_TEL.Text = Common.comVarUser_TEL;
            R_FCL.xr_FM_FAX.Text = Common.comVarUser_Fax;
            R_FCL.xr_FM_EMAIL.Text = Common.comVarUserEMail;
            R_FCL.xr_FM_MOBILE.Text = Common.comVarUser_Mobile;

            ReportPrintTool printTool = new ReportPrintTool(R_FCL);
            printTool.ShowPreviewDialog();
        }
    }
}