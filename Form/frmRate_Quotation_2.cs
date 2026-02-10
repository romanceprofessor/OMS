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
using System.Data.SqlClient;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.Report;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Views.Grid;


namespace OMS.Form
{
    public partial class frmRate_Quotation_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();
        DataTable dt_3 = new DataTable();

        DataTable dt_Cust_Type = new DataTable();
        DataTable dt_Cust4 = new DataTable();

        DataTable _tbl_OF = new DataTable();
        DataTable _tbl_PC = new DataTable();
        DataTable _tbl_LC = new DataTable();
        DataTable _tbl_OC = new DataTable();

        SqlDataReader dr_1;

        private DataTable Create_Table_OF()
        {
            //=====
            _tbl_OF.Columns.Add("seq", typeof(string));
            _tbl_OF.Columns.Add("pol_code", typeof(string));
            _tbl_OF.Columns.Add("pol_name", typeof(string));
            _tbl_OF.Columns.Add("pod_code", typeof(string));
            _tbl_OF.Columns.Add("pod_name", typeof(string));
            _tbl_OF.Columns.Add("liner_code", typeof(string));
            _tbl_OF.Columns.Add("liner_name", typeof(string));
            _tbl_OF.Columns.Add("cntr_type", typeof(string));
            _tbl_OF.Columns.Add("o_rate", typeof(string));
            _tbl_OF.Columns.Add("s_rate", typeof(string));
            _tbl_OF.Columns.Add("s_quantity", typeof(string));
            _tbl_OF.Columns.Add("s_unit", typeof(string));
            _tbl_OF.Columns.Add("s_amount", typeof(string));

            return _tbl_OF;
        }

        private DataTable Create_Table_PC()
        {
            //=====
            _tbl_PC.Columns.Add("seq", typeof(string));
            _tbl_PC.Columns.Add("frt_disp_name", typeof(string));
            _tbl_PC.Columns.Add("cntr_type", typeof(string));
            _tbl_PC.Columns.Add("quo_gubun", typeof(string));
            _tbl_PC.Columns.Add("o_rate", typeof(string));
            _tbl_PC.Columns.Add("s_rate", typeof(string));
            _tbl_PC.Columns.Add("s_quantity", typeof(string));
            _tbl_PC.Columns.Add("s_unit", typeof(string));
            _tbl_PC.Columns.Add("s_amount", typeof(string));

            return _tbl_PC;
        }

        private DataTable Create_Table_LC()
        {
            //=====
            _tbl_LC.Columns.Add("seq", typeof(string));
            _tbl_LC.Columns.Add("frt_disp_name", typeof(string));
            _tbl_LC.Columns.Add("cntr_type", typeof(string));
            _tbl_LC.Columns.Add("quo_gubun", typeof(string));
            _tbl_LC.Columns.Add("o_rate", typeof(string));
            _tbl_LC.Columns.Add("s_rate", typeof(string));
            _tbl_LC.Columns.Add("s_quantity", typeof(string));
            _tbl_LC.Columns.Add("s_unit", typeof(string));
            _tbl_LC.Columns.Add("s_amount", typeof(string));
            _tbl_LC.Columns.Add("s_vat", typeof(string));

            return _tbl_LC;
        }

        private DataTable Create_Table_OC()
        {
            //=====
            _tbl_OC.Columns.Add("seq", typeof(string));
            _tbl_OC.Columns.Add("frt_disp_name", typeof(string));
            _tbl_OC.Columns.Add("cntr_type", typeof(string));
            _tbl_OC.Columns.Add("quo_gubun", typeof(string));
            _tbl_OC.Columns.Add("o_rate", typeof(string));
            _tbl_OC.Columns.Add("s_rate", typeof(string));
            _tbl_OC.Columns.Add("s_quantity", typeof(string));
            _tbl_OC.Columns.Add("s_unit", typeof(string));
            _tbl_OC.Columns.Add("s_amount", typeof(string));
            _tbl_OC.Columns.Add("s_vat", typeof(string));

            return _tbl_OC;
        }



        public frmRate_Quotation_2()
        {
            InitializeComponent();

            //=====
            grd_List_OF.DataSource = Create_Table_OF();
            grd_List_PC.DataSource = Create_Table_PC();
            grd_List_LC.DataSource = Create_Table_LC();
            grd_List_OC.DataSource = Create_Table_OC();

        }

        //===== ENTER =====\\
        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PIC_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC.Properties.PopupControl = pop_Help1;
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

        //===== PROPERTIES POPUP =====\\
        private void pop_Cust_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Liner("S");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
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

        //===== LEAVE POPUP =====\\
        public void pop_Cust_ID_Leave(object sender, EventArgs e)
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
                txt_Cust_Name.Text = dt_1.Rows[0]["cust_kname"].ToString();
                //pop_Carr.Focus();

                pop_PIC.Text = "01";

                search_Cust_4(pop_Cust_ID.Text.Trim());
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
                panelControl2.Location = new Point(109, 283);
                panelControl2.Visible = true;
            }

            grd_List.DataSource = dt_2;
            grd_List_View.RefreshData();

            dt_1.Dispose();
            dt_2.Dispose();
        }


        //===== Search_Code_Grid_View =====\\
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

        //===== DoubleClick =====\\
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
                case "[ CUSTOMS CODE ]": { pop_Customs.Text = sCode; break; }
                case "[ INSURANCE CODE ]": { pop_Insurance.Text = sCode; break; }
                case "[ TRUCK CODE ]": { pop_Truck.Text = sCode; break; }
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
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POL CODE ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ POD CODE  ]": { search_Code_Grid_View("PORT_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ PIC CODE ]": { search_Code_Grid_View("PIC_NAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ CUSTOMS CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ TRUCK CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }

                    default: { break; }
                }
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

            pop_Customs.ClosePopup();
            pop_Insurance.ClosePopup();
            pop_Truck.ClosePopup();

            //=====
            dt_1.Dispose();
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
                dtm_Exc_Date.Text = dr_1["exc_date"].ToString();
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
                search_Quo_Work_Request();
                search_Quo_FRT();
                search_Quo_PC();
                search_Quo_LC();
                search_Quo_OC();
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
            string sPOL_Code, sPOL_Name, sPOD_Code, sPOD_Name, sLiner_Code, sLiner_Name;

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            //=====
            _tbl_OF.Clear();
            grd_List_OF.DataSource = null;
            grd_List_OF.DataSource = _tbl_OF;
            Application.DoEvents();

            dr_1 = f_sl_quo_frt.get_Quo_FRT(txt_Quotation_No.Text.Trim());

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
                    sLiner_Name = dr_1["liner_name"].ToString();

                    //=====
                    pop_POL_ID.Text = sPOL_Code.Trim();
                    txt_POL_Name.Text = sPOL_Name.Trim();
                    pop_POD_ID.Text = sPOD_Code.Trim();
                    txt_POD_Name.Text = sPOD_Name.Trim();
                    txt_Liner_Code.Text = sLiner_Code.Trim();
                    txt_Liner_Name.Text = sLiner_Name.Trim();

                    //=====
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pol_code", sPOL_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pol_name", sPOL_Name);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pod_code", sPOD_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "pod_name", sPOD_Name);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "liner_code", sLiner_Code);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "liner_name", sLiner_Name);
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "cntr_type", dr_1["cntr_type"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "o_rate", dr_1["o_rate"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_rate", dr_1["s_rate"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_quantity", dr_1["s_quantity"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_unit", dr_1["s_unit"].ToString());
                    grd_List_View_OF.SetRowCellValue(iRowHandle, "s_amount", dr_1["s_amount"].ToString());
                }
            }

            dr_1.Close();

            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;

        }

        public void search_Quo_PC()
        {
            //=====
            int iRowHandle;

            //=====
            _tbl_PC.Clear();
            grd_List_PC.DataSource = null;
            grd_List_PC.DataSource = _tbl_PC;
            Application.DoEvents();

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            dr_1 = f_sl_quo_oth.get_Quo_OTH(txt_Quotation_No.Text.Trim(), "PORT");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    grd_List_View_PC.AddNewRow();
                    iRowHandle = grd_List_View_PC.GetRowHandle(grd_List_View_PC.DataRowCount);

                    grd_List_View_PC.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "frt_code", dr_1["frt_code"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "frt_disp_name", dr_1["frt_disp_name"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "cntr_type", dr_1["cntr_type"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "o_rate", dr_1["o_rate"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_rate", dr_1["s_rate"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", dr_1["s_quantity"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_unit", dr_1["s_unit"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", dr_1["s_amount"].ToString().Trim());
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_vat", dr_1["s_unit"].ToString().Trim());
                }
            }

            dr_1.Close();

            grd_List_View_PC.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;
        }

        public void search_Quo_LC()
        {
            //=====
            int iRowHandle;
            
            //=====
            _tbl_LC.Clear();
            grd_List_LC.DataSource = null;
            grd_List_LC.DataSource = _tbl_LC;
            Application.DoEvents();

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            dr_1 = f_sl_quo_oth.get_Quo_OTH(txt_Quotation_No.Text.Trim(), "LOCAL");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    grd_List_View_LC.AddNewRow();
                    iRowHandle = grd_List_View_LC.GetRowHandle(grd_List_View_LC.DataRowCount);
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "frt_code", dr_1["frt_code"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "frt_disp_name", dr_1["frt_disp_name"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "cntr_type", dr_1["cntr_type"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "o_rate", dr_1["o_rate"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "s_rate", dr_1["s_rate"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "s_quantity", dr_1["s_quantity"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "s_unit", dr_1["s_unit"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "s_amount", dr_1["s_amount"].ToString().Trim());
                    grd_List_View_LC.SetRowCellValue(iRowHandle, "s_vat", dr_1["s_unit"].ToString().Trim());
                }
            }

            dr_1.Close();

            grd_List_View_LC.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;
        }

        public void search_Quo_OC()
        {
            //=====
            int iRowHandle;

            //=====
            _tbl_OC.Clear();
            grd_List_OC.DataSource = null;
            grd_List_OC.DataSource = _tbl_OC;
            Application.DoEvents();

            //=====
            if (txt_Quotation_No.Text == "")
                return;

            dr_1 = f_sl_quo_oth.get_Quo_OTH(txt_Quotation_No.Text.Trim(), "OVERSEA");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    grd_List_View_OC.AddNewRow();
                    iRowHandle = grd_List_View_OC.GetRowHandle(grd_List_View_OC.DataRowCount);
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "frt_code", dr_1["frt_code"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "frt_disp_name", dr_1["frt_disp_name"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "cntr_type", dr_1["cntr_type"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "o_rate", dr_1["o_rate"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "s_rate", dr_1["s_rate"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "s_quantity", dr_1["s_quantity"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "s_unit", dr_1["s_unit"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "s_amount", dr_1["s_amount"].ToString().Trim());
                    grd_List_View_OC.SetRowCellValue(iRowHandle, "s_vat", dr_1["s_unit"].ToString().Trim());
                }
            }

            dr_1.Close();

            grd_List_View_OC.RefreshData();

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void search_Quo_Work_Request()
        {
            //=====
            string sChk_Customs = null, sChk_Truck = null;
            string sChk_Insurance = null, sChk_Doc = null;
            string sChk_Packing = null, sChk_CFS = null;
            string sChk_M_Booking = null, sChk_M_PreAlret = null, sChk_M_Arrival = null;
            string sChk_M_DO = null, sChk_M_SSR_Report = null;

            //=====
            dr_1 = f_sl_quo_work_request.get_Quo_Work_Request(txt_Quotation_No.Text.Trim());

            if (dr_1.HasRows)
            {
                //=====
                dr_1.Read();
                sChk_Customs = dr_1["customs_chk"].ToString();
                sChk_Truck = dr_1["truck_chk"].ToString();
                sChk_Insurance = dr_1["insu_chk"].ToString();
                sChk_Doc = dr_1["doc_chk"].ToString();
                sChk_Packing = dr_1["packing_chk"].ToString();
                sChk_CFS = dr_1["cfs_chk"].ToString();
                sChk_M_Booking = dr_1["mail_0_chk"].ToString();
                sChk_M_PreAlret = dr_1["mail_1_chk"].ToString();
                sChk_M_Arrival = dr_1["mail_2_chk"].ToString();
                sChk_M_DO = dr_1["mail_3_chk"].ToString();
                sChk_M_SSR_Report = dr_1["mail_4_chk"].ToString();

                pop_Customs.Text = dr_1["customs"].ToString();
                txt_Customs_Name.Text = dr_1["customs_comp"].ToString();
                pop_Truck.Text = dr_1["truck"].ToString();
                txt_Truck_Name.Text = dr_1["truck_comp"].ToString();
                pop_Insurance.Text = dr_1["insu"].ToString();
                txt_Insurance_Name.Text = dr_1["insu_comp"].ToString();
                txt_Packing_Comp.Text = dr_1["packing_comp"].ToString();
                txt_CFS_Comp.Text = dr_1["cfs_comp"].ToString();

                if (sChk_Customs == "Y") chk_Customs.Checked = true;
                if (sChk_Truck == "Y") chk_Truck_Arrange.Checked = true;
                if (sChk_Insurance == "Y") chk_Insurance.Checked = true;
                if (sChk_Doc == "Y") chk_Doc_Create.Checked = true;
                if (sChk_Packing == "Y") chk_Packing.Checked = true;
                if (sChk_CFS == "Y") chk_cfs.Checked = true;
                if (sChk_M_Booking == "Y") chk_M_Booking.Checked = true;
                if (sChk_M_PreAlret == "Y") chk_M_Pre_Alert.Checked = true;
                if (sChk_M_Arrival == "Y") chk_M_Arrival_Notics.Checked = true;
                if (sChk_M_DO == "Y") chk_M_DO.Checked = true;
                if (sChk_M_SSR_Report == "Y") chk_M_SSR_Report.Checked = true;

            }
            dr_1.Close();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sQuotation_No;
            
            //=====
            if (chk_Customs.Checked == false       && chk_Insurance.Checked == false        && chk_Packing.Checked == false && 
                chk_Truck_Arrange.Checked == false && chk_Doc_Create.Checked == false       && chk_cfs.Checked == false     && chk_M_Booking.Checked == false &&
                chk_M_Pre_Alert.Checked == false   && chk_M_Arrival_Notics.Checked == false && chk_M_DO.Checked == false    &&
                chk_M_SSR_Report.Checked == false  && pop_Customs.Text == ""                && txt_Customs_Name.Text == ""  && pop_Insurance.Text == ""       &&
                txt_Insurance_Name.Text == ""      && txt_Packing_Comp.Text == ""           && pop_Truck.Text == ""         && txt_Truck_Name.Text == "")
            {
                XtraMessageBox.Show("Please Check Work Request...", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            
            //=====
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
                sResult = f_sl_quotation.save_Quo_2(this, sQuotation_No.Trim());
                sResult = f_sl_quo_work_request.save_Quo_Work_Request(this, sQuotation_No.Trim());
                save_Quo_OF(sQuotation_No.Trim());
                save_Quo_PC(sQuotation_No.Trim());
                save_Quo_LC(sQuotation_No.Trim());
                save_Quo_OC(sQuotation_No.Trim());
                txt_Quotation_No.Text = sQuotation_No.Trim();
                form_Clear(); search_Quo(); Application.DoEvents();
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Up-Date ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                //=====
                sResult = f_sl_quotation.update_Quo_2(this);
                sResult = f_sl_quo_work_request.update_Quo_Work_Request(this);
                sResult = f_sl_quo_frt.delete_Quo_FRT(txt_Quotation_No.Text.Trim());
                sResult = f_sl_quo_oth.delete_Quo_OTH(txt_Quotation_No.Text.Trim());
                save_Quo_OF(txt_Quotation_No.Text.Trim());
                save_Quo_PC(txt_Quotation_No.Text.Trim());
                save_Quo_LC(txt_Quotation_No.Text.Trim());
                save_Quo_OC(txt_Quotation_No.Text.Trim());
                form_Clear(); search_Quo(); Application.DoEvents();
            }
        }

        public void save_Quo_OF(string sArg_Quo_No)
        {
            //=====
            string sSeq = "", sCntr_Type = "", sO_Rate = "", sS_Rate = "", sS_Quantity = "", sS_Unit = "", sS_Amount = "";

            string sResult = null;

            for (int i = 0; i <= grd_List_View_OF.DataRowCount - 1; i++)
            {
                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["seq"]) != null)
                    sSeq = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]) != null)
                    sCntr_Type = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]).ToString().Trim();
                else
                    sCntr_Type = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_rate"]) != null)
                    sO_Rate = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["o_rate"]).ToString().Trim();
                else
                    sO_Rate = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_rate"]) != null)
                    sS_Rate = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_rate"]).ToString().Trim();
                else
                    sS_Rate = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]) != null)
                    sS_Quantity = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]).ToString().Trim();
                else
                    sS_Quantity = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_unit"]) != null)
                    sS_Unit = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_unit"]).ToString().Trim();
                else
                    sS_Unit = "";

                if (grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_amount"]) != null)
                    sS_Amount = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_amount"]).ToString().Trim();
                else
                    sS_Amount = "";
             
                //=====
                sResult = f_sl_quo_frt.save_Quo_FRT(sArg_Quo_No.Trim(),         sSeq,                   pop_POL_ID.Text.Trim(), 
                                                    txt_POL_Name.Text.Trim(),   pop_POD_ID.Text.Trim(), txt_POD_Name.Text.Trim(),
                                                    txt_Liner_Code.Text.Trim(), txt_Liner_Name.Text.Trim(),
                                                    sCntr_Type, sO_Rate,        sS_Rate,                sS_Quantity, sS_Unit, sS_Amount);
                
            }
        }

        public void save_Quo_PC(string sArg_Quo_No)
        {
            //=====
            string sSeq = "", sFrt_Disp_Name = "", sCntr_Type = "", sO_Rate = "", sS_Rate = "", sS_Quantity = "", sS_Unit = "", sS_Amount = "";
            string sResult = null;

            for (int i = 0; i <= grd_List_View_PC.DataRowCount - 1; i++)
            {
                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["seq"]) != null)
                    sSeq = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["frt_disp_name"]) != null)
                    sFrt_Disp_Name = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["frt_disp_name"]).ToString().Trim();
                else
                    sFrt_Disp_Name = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["cntr_type"]) != null)
                    sCntr_Type = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["cntr_type"]).ToString().Trim();
                else
                    sCntr_Type = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["o_rate"]) != null)
                    sO_Rate = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["o_rate"]).ToString().Trim();
                else
                    sO_Rate = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_rate"]) != null)
                    sS_Rate = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_rate"]).ToString().Trim();
                else
                    sS_Rate = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_quantity"]) != null)
                    sS_Quantity = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_quantity"]).ToString().Trim();
                else
                    sS_Quantity = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_unit"]) != null)
                    sS_Unit = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_unit"]).ToString().Trim();
                else
                    sS_Unit = "";

                if (grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_amount"]) != null)
                    sS_Amount = grd_List_View_PC.GetRowCellValue(i, grd_List_View_PC.Columns["s_amount"]).ToString().Trim();
                else
                    sS_Amount = "";

                sResult = f_sl_quo_oth.save_Quo_OTH(sArg_Quo_No.Trim(), "PORT", sSeq, sFrt_Disp_Name.Trim(), sCntr_Type, sO_Rate, sS_Rate, sS_Quantity, sS_Unit, sS_Amount, "");
            }
        }

        public void save_Quo_LC(string sArg_Quo_No)
        {
            //=====
            string sSeq = "", sFrt_Disp_Name = "", sCntr_Type = "", sO_Rate = "", sS_Rate = "", sS_Quantity = "", sS_Unit = "", sS_Amount = "", sS_Vat = "";
            string sResult = null;

            for (int i = 0; i <= grd_List_View_LC.DataRowCount - 1; i++)
            {
                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["seq"]) != null)
                    sSeq = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["frt_disp_name"]) != null)
                    sFrt_Disp_Name = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["frt_disp_name"]).ToString().Trim();
                else
                    sFrt_Disp_Name = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["cntr_type"]) != null)
                    sCntr_Type = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["cntr_type"]).ToString().Trim();
                else
                    sCntr_Type = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["o_rate"]) != null)
                    sO_Rate = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["o_rate"]).ToString().Trim();
                else
                    sO_Rate = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_rate"]) != null)
                    sS_Rate = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_rate"]).ToString().Trim();
                else
                    sS_Rate = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_quantity"]) != null)
                    sS_Quantity = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_quantity"]).ToString().Trim();
                else
                    sS_Quantity = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_unit"]) != null)
                    sS_Unit = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_unit"]).ToString().Trim();
                else
                    sS_Unit = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_amount"]) != null)
                    sS_Amount = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_amount"]).ToString().Trim();
                else
                    sS_Amount = "";

                if (grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_vat"]) != null)
                    sS_Vat = grd_List_View_LC.GetRowCellValue(i, grd_List_View_LC.Columns["s_vat"]).ToString().Trim();
                else
                    sS_Vat = "";

                sResult = f_sl_quo_oth.save_Quo_OTH(sArg_Quo_No.Trim(), "LOCAL", sSeq, sFrt_Disp_Name.Trim(), sCntr_Type, sO_Rate, sS_Rate, sS_Quantity, sS_Unit, sS_Amount, sS_Vat);

            }
        }

        public void save_Quo_OC(string sArg_Quo_No)
        {
            //=====
            string sSeq = "", sFrt_Disp_Name = "", sCntr_Type = "", sO_Rate = "", sS_Rate = "", sS_Quantity = "", sS_Unit = "", sS_Amount = "", sS_Vat = "";
            string sResult = null;

            for (int i = 0; i <= grd_List_View_OC.DataRowCount - 1; i++)
            {
                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["seq"]) != null)
                    sSeq = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["seq"]).ToString().Trim();
                else
                    sSeq = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["frt_disp_name"]) != null)
                    sFrt_Disp_Name = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["frt_disp_name"]).ToString().Trim();
                else
                    sFrt_Disp_Name = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["cntr_type"]) != null)
                    sCntr_Type = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["cntr_type"]).ToString().Trim();
                else
                    sCntr_Type = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["o_rate"]) != null)
                    sO_Rate = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["o_rate"]).ToString().Trim();
                else
                    sO_Rate = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_rate"]) != null)
                    sS_Rate = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_rate"]).ToString().Trim();
                else
                    sS_Rate = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_quantity"]) != null)
                    sS_Quantity = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_quantity"]).ToString().Trim();
                else
                    sS_Quantity = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_unit"]) != null)
                    sS_Unit = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_unit"]).ToString().Trim();
                else
                    sS_Unit = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_amount"]) != null)
                    sS_Amount = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_amount"]).ToString().Trim();
                else
                    sS_Amount = "";

                if (grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_vat"]) != null)
                    sS_Vat = grd_List_View_OC.GetRowCellValue(i, grd_List_View_OC.Columns["s_vat"]).ToString().Trim();
                else
                    sS_Vat = "";

                sResult = f_sl_quo_oth.save_Quo_OTH(sArg_Quo_No.Trim(), "OVERSEA", sSeq, sFrt_Disp_Name.Trim(), sCntr_Type, sO_Rate, sS_Rate, sS_Quantity, sS_Unit, sS_Amount, sS_Vat);
            }
        }

        public string get_ExChange(string sArg_Curr)
        {
            string sExc_Rate = null;

            //=====
            if (dtm_Exc_Date.Text == "")
                return "0";

            if (sArg_Curr.Trim() == "")
                return "0";

            //=====
            dt_3 = f_co_exchange.get_Exchange(dtm_Exc_Date.Text.Trim().Replace("-", ""), sArg_Curr.Trim(), 1);

            if (dt_3.Rows.Count > 0)
            {
                sExc_Rate = dt_3.Rows[0]["tt_buying"].ToString();
                //txt_Exc_Unit.Text = dt_3.Rows[0]["ex_unit"].ToString();
            }
            dt_3.Dispose();

            return sExc_Rate;
        }

        private void frmRate_Quotation_2_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Exc_Date.Text = Common.GetSystemDate();
            dtm_Exc_Date_Leave(null, null);
            dtm_Write.Text = Common.GetSystemDate();

            //===== PORT
            dr_1 = f_sl_quo_basis.get_Quo_Basis("PORT");

            if (dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    cbo_PORT.Properties.Items.Add(dr_1["frt_disp_name"].ToString());
                }
            }

            dr_1.Close();

            //===== LOCAL
            dr_1 = f_sl_quo_basis.get_Quo_Basis("LOCAL");

            if (dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    cbo_LOCAL.Properties.Items.Add(dr_1["frt_disp_name"].ToString());
                }
            }

            //===== OVERSEAS
            dr_1 = f_sl_quo_basis.get_Quo_Basis("OVERSEA");

            if (dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    cbo_OVERSEAS.Properties.Items.Add(dr_1["frt_disp_name"].ToString());
                }
            }


        }

        private void dtm_Exc_Date_Leave(object sender, EventArgs e)
        {
            txt_Exc_Rate.Text = get_ExChange(txt_Curr.Text.Trim());
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sLiner_Code, sLiner_Name, sPOL_Code, sPOL_Name, sPOD_Code, sPOD_Name;
            string sB20FT = null, sB40FT = null, sB40HC = null;
            string sSeq = null;
            string[] sCntr_Type = { "20FT", "40FT", "40HC" };
            int iRowHandle_1, iRowHandle_2;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            sPOL_Code = pop_POL_ID.Text.Trim();
            sPOL_Name = txt_POL_Name.Text.Trim();
            sPOD_Code = pop_POD_ID.Text.Trim();
            sPOD_Name = txt_POD_Name.Text.Trim();

            iRowHandle_1 = grd_List_View.FocusedRowHandle;

            if (iRowHandle_1 >= 0)
            {
                if (!grd_List_View.IsEmpty)
                {
                    //======
                    sLiner_Code = grd_List_View.GetRowCellValue(iRowHandle_1, "liner_id").ToString();
                    sLiner_Name = grd_List_View.GetRowCellValue(iRowHandle_1, "liner_name").ToString();
                    sB20FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_20ft").ToString();
                    sB40FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40ft").ToString();
                    sB40HC = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40hc").ToString();

                    //=====
                    txt_Liner_Code.Text = sLiner_Code.Trim();
                    txt_Liner_Name.Text = sLiner_Name.Trim();

                    for (int i = 0; i < 3; i ++)
                    {
                        sSeq = (grd_List_View_OF.DataRowCount + 1).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("0");

                        grd_List_View_OF.AddNewRow();

                        iRowHandle_2 = grd_List_View_OF.GetRowHandle(grd_List_View_OF.DataRowCount);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "seq", sSeq);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_code", sPOL_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_name", sPOL_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_code", sPOD_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_name", sPOD_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "liner_code", sLiner_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "liner_name", sLiner_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "cntr_type", sCntr_Type[i]);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "o_rate", sB20FT);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_rate", "");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_quantity", "");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_unit", "CNTR");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_amount", "");
                    }
                   
                }
            }

            //=====
            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();
            Application.DoEvents();

            //===== Clear
            //pop_POL_ID.Text = ""; txt_POL_Name.Text = "";
            //pop_POD_ID.Text = ""; txt_POD_Name.Text = "";

            Cursor.Current = Cursors.Default;

            panelControl2.Visible = false;
            dtm_Exc_Date.Focus();
        }

        private void cmd_OF_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_OF.DeleteRow(grd_List_View_OF.FocusedRowHandle);
        }

        private void cmd_PC_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq = "";
            string sCntr_Type = "", sCntr_Type_2 = "", sO_Rate = "", sUnit = "", sQuantity = "", sDisp_Name = "";

            for (int i = 0; i < grd_List_View_OF.DataRowCount; i++)
            {
                sCntr_Type = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]).ToString();
                sQuantity = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]).ToString();

                switch (sCntr_Type.Trim())
                {
                    case "20FT": sCntr_Type_2 = "c_20ft"; break;
                    case "40FT": sCntr_Type_2 = "c_40ft"; break;
                    case "40HC": sCntr_Type_2 = "c_40hc"; break;
                }

                grd_List_View_PC.AddNewRow();
                sSeq = (grd_List_View_PC.DataRowCount + 1).ToString();
                sSeq = Int32.Parse(sSeq).ToString("0");
                iRowHandle = grd_List_View_PC.GetRowHandle(grd_List_View_PC.DataRowCount);
                grd_List_View_PC.SetRowCellValue(iRowHandle, "seq", sSeq);

                sDisp_Name = cbo_PORT.Text.Trim();

                grd_List_View_PC.SetRowCellValue(iRowHandle, "frt_disp_name", sDisp_Name.Trim());

                //=====
                if (cbo_PORT.Text == "WHAFAGE")
                    dr_1 = f_sl_quo_basis.get_Quo_Basis_1("ONCE", "PORT", cbo_PORT.Text.Trim(), pop_POL_ID.Text.Trim());
                else
                    dr_1 = f_sl_quo_basis.get_Quo_Basis_1("ONCE", "PORT", cbo_PORT.Text.Trim(), "");
                

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        sO_Rate = dr_1[sCntr_Type_2].ToString().Trim();
                        sUnit = dr_1["unit"].ToString().Trim();
                    }
                }
                dr_1.Close();

                if (sO_Rate == "" || sO_Rate == "?") sO_Rate = "0";
                if (sQuantity == "") sQuantity = "0";

                grd_List_View_PC.SetRowCellValue(iRowHandle, "cntr_type", sCntr_Type);
                grd_List_View_PC.SetRowCellValue(iRowHandle, "o_rate", sO_Rate);
                grd_List_View_PC.SetRowCellValue(iRowHandle, "s_rate", sO_Rate);

                if (sDisp_Name == "DOCUMENT FEE" || sDisp_Name == "SEAL FEE")
                {
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", "1");
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse("1")).ToString());
                }
                else
                {
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", sQuantity);
                    grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse(sQuantity.Trim())).ToString());
                }

                
                grd_List_View_PC.SetRowCellValue(iRowHandle, "s_unit", sUnit);
                
            }

            grd_List_View_PC.RefreshData();
        }

        private void cmd_PC_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_PC.DeleteRow(grd_List_View_PC.FocusedRowHandle);
        }

        private void cmd_LC_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq = "";
            string sCntr_Type = "", sCntr_Type_2 = "", sO_Rate = "", sUnit = "", sQuantity = "";

            for (int i = 0; i < grd_List_View_OF.DataRowCount; i++)
            {
                sCntr_Type = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]).ToString();
                sQuantity = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]).ToString();

                switch (sCntr_Type.Trim())
                {
                    case "20FT": sCntr_Type_2 = "c_20ft"; break;
                    case "40FT": sCntr_Type_2 = "c_40ft"; break;
                    case "40HC": sCntr_Type_2 = "c_40hc"; break;
                }

                grd_List_View_LC.AddNewRow();
                sSeq = (grd_List_View_LC.DataRowCount + 1).ToString();
                sSeq = Int32.Parse(sSeq).ToString("0");
                iRowHandle = grd_List_View_LC.GetRowHandle(grd_List_View_LC.DataRowCount);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "seq", sSeq);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "frt_disp_name", cbo_LOCAL.Text.Trim());

                //=====
                dr_1 = f_sl_quo_basis.get_Quo_Basis_1("ONCE", "LOCAL", cbo_LOCAL.Text.Trim(), "");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        sO_Rate = dr_1[sCntr_Type_2].ToString().Trim();
                        sUnit = dr_1["unit"].ToString().Trim();
                    }
                }
                dr_1.Close();

                //=====
                if (sO_Rate == "" || sO_Rate == "?") sO_Rate = "0";
                if (sQuantity == "") sQuantity = "0";

                grd_List_View_LC.SetRowCellValue(iRowHandle, "cntr_type", sCntr_Type);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "o_rate", sO_Rate);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "s_rate", sO_Rate);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "s_quantity", sQuantity);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "s_unit", sUnit);
                grd_List_View_LC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse(sQuantity)).ToString());
                grd_List_View_LC.SetRowCellValue(iRowHandle, "s_vat", "0");
            }

            grd_List_View_LC.RefreshData();
        }

        private void cmd_LC_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_LC.DeleteRow(grd_List_View_PC.FocusedRowHandle);
        }

        private void cmd_OC_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq = "";
            string sCntr_Type = "", sCntr_Type_2 = "", sO_Rate = "", sUnit = "", sQuantity = "";

            for (int i = 0; i < grd_List_View_OF.DataRowCount; i++)
            {
                sCntr_Type = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]).ToString();
                sQuantity = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]).ToString();

                switch (sCntr_Type.Trim())
                {
                    case "20FT": sCntr_Type_2 = "c_20ft"; break;
                    case "40FT": sCntr_Type_2 = "c_40ft"; break;
                    case "40HC": sCntr_Type_2 = "c_40hc"; break;
                }

                grd_List_View_OC.AddNewRow();
                sSeq = (grd_List_View_OC.DataRowCount + 1).ToString();
                sSeq = Int32.Parse(sSeq).ToString("0");
                iRowHandle = grd_List_View_OC.GetRowHandle(grd_List_View_OC.DataRowCount);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "seq", sSeq);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "frt_disp_name", cbo_OVERSEAS.Text.Trim());

                //=====
                dr_1 = f_sl_quo_basis.get_Quo_Basis_1("ONCE", "OVERSEA", cbo_OVERSEAS.Text.Trim(), "");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        sO_Rate = dr_1[sCntr_Type_2].ToString().Trim();
                        sUnit = dr_1["unit"].ToString().Trim();
                    }
                }
                dr_1.Close();
                
                //=====
                if (sO_Rate == "" || sO_Rate == "?") sO_Rate = "0";
                if (sQuantity == "") sQuantity = "0";

                grd_List_View_OC.SetRowCellValue(iRowHandle, "cntr_type", sCntr_Type);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "o_rate", sO_Rate);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "s_rate", sO_Rate);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "s_quantity", sQuantity);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "s_unit", sUnit);
                grd_List_View_OC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse(sQuantity)).ToString());
                grd_List_View_OC.SetRowCellValue(iRowHandle, "s_vat", "0");

            }
            grd_List_View_OC.RefreshData();
         
        }

        private void cmd_OC_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View_OC.DeleteRow(grd_List_View_PC.FocusedRowHandle);
        }

        private void cmd_Basis_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq = "";
            string sCntr_Type = "", sCntr_Type_2 = "", sQuantity = "", sO_Rate = "", sDisp_Name = "";

            for (int i = 0; i < grd_List_View_OF.DataRowCount; i++)
            {
                sCntr_Type = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["cntr_type"]).ToString();
                sQuantity = grd_List_View_OF.GetRowCellValue(i, grd_List_View_OF.Columns["s_quantity"]).ToString();

                switch (sCntr_Type.Trim())
                {
                    case "20FT": sCntr_Type_2 = "c_20ft"; break;
                    case "40FT": sCntr_Type_2 = "c_40ft"; break;
                    case "40HC": sCntr_Type_2 = "c_40hc"; break;
                }

                dr_1 = f_sl_quo_basis.get_Quo_Basis_1("EXCLUDE", "PORT", "WHAFAGE", "");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_List_View_PC.AddNewRow();
                        sSeq = (grd_List_View_PC.DataRowCount + 1).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("0");
                        iRowHandle = grd_List_View_PC.GetRowHandle(grd_List_View_PC.DataRowCount);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "seq", sSeq);

                        sDisp_Name = dr_1["frt_disp_name"].ToString();

                        grd_List_View_PC.SetRowCellValue(iRowHandle, "frt_disp_name", sDisp_Name.Trim());

                        sO_Rate = dr_1[sCntr_Type_2].ToString();

                        if (sO_Rate == "" || sO_Rate == "?") sO_Rate = "0";
                        if (sQuantity == "") sQuantity = "0";
                        

                        grd_List_View_PC.SetRowCellValue(iRowHandle, "cntr_type", sCntr_Type);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "o_rate", sO_Rate.Trim());
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_rate", sO_Rate.Trim());

                        if (sDisp_Name == "DOCUMENT FEE" || sDisp_Name == "SEAL FEE")
                        {
                            grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", "1");
                            grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse("1")).ToString());
                        }
                        else
                        {
                            grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", sQuantity);
                            grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse(sQuantity.Trim())).ToString());
                        }

                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_unit", dr_1["unit"].ToString().Trim());
                        
                    }
                }
                dr_1.Close();

                dr_1 = f_sl_quo_basis.get_Quo_Basis_1("ONCE", "PORT", "WHAFAGE", pop_POL_ID.Text.Trim());

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        grd_List_View_PC.AddNewRow();
                        sSeq = (grd_List_View_PC.DataRowCount + 1).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("0");
                        iRowHandle = grd_List_View_PC.GetRowHandle(grd_List_View_PC.DataRowCount);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "seq", sSeq);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "frt_disp_name", dr_1["frt_disp_name"].ToString());

                        sO_Rate = dr_1[sCntr_Type_2].ToString();

                        if (sO_Rate == "" || sO_Rate == "?")
                            sO_Rate = "0";

                        if (sQuantity == "") sQuantity = "0";

                        grd_List_View_PC.SetRowCellValue(iRowHandle, "cntr_type", sCntr_Type);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "o_rate", sO_Rate.Trim());
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_rate", sO_Rate.Trim());
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_quantity", sQuantity);
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_unit", dr_1["unit"].ToString().Trim());
                        grd_List_View_PC.SetRowCellValue(iRowHandle, "s_amount", (Double.Parse(sO_Rate.Trim()) * Double.Parse(sQuantity)).ToString());
                    }
                }
                dr_1.Close();

            }

            grd_List_View_PC.BeginDataUpdate();

            try
            {
                grd_List_View_PC.ClearSorting();
                grd_List_View_PC.Columns["cntr_type"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;
                grd_List_View_PC.Columns["s_unit"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;
            }
            finally
            {
                grd_List_View_PC.EndDataUpdate();
            }
           
            grd_List_View_PC.RefreshData();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete ?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sResult = f_sl_quotation.delete_Quo(txt_Quotation_No.Text.Trim());
            sResult = f_sl_quo_work_request.delete_Quo_Work_Request(txt_Quotation_No.Text.Trim());
            sResult = f_sl_quo_frt.delete_Quo_FRT(txt_Quotation_No.Text.Trim());
            sResult = f_sl_quo_oth.delete_Quo_OTH(txt_Quotation_No.Text.Trim());

        }

        private void grd_List_View_OF_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            if (e.Column.FieldName == "o_rate" || e.Column.FieldName == "s_rate" || e.Column.FieldName == "s_quantity" || e.Column.FieldName == "s_amount")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "" && sTemp != "0") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_List_View_PC_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            if (e.Column.FieldName == "o_rate" || e.Column.FieldName == "s_rate" || e.Column.FieldName == "s_quantity" || e.Column.FieldName == "s_amount")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "" && sTemp != "0") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_List_View_LC_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            if (e.Column.FieldName == "o_rate" || e.Column.FieldName == "s_rate" || e.Column.FieldName == "s_quantity" || e.Column.FieldName == "s_amount")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "" && sTemp != "0") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_List_View_OC_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = "";

            if (e.Column.FieldName == "o_rate" || e.Column.FieldName == "s_rate" || e.Column.FieldName == "s_quantity" || e.Column.FieldName == "s_amount")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "" && sTemp != "0") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        //===== KEY PRESS
        private void rep_OF_O_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OF_S_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OF_S_Quantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OF_S_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_PC_O_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_PC_S_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_PC_S_Quantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_PC_S_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_LC_O_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_LC_S_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_LC_S_Quantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_LC_S_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OC_O_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OC_S_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OC_S_Quantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void rep_OC_S_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            //=====
            Common.p_Check_Number(sender, e);
        }

        private void grd_List_View_OF_CellValueChanged(object sender, DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e)
        {
            string s_Rate = "", s_Quantity = "";

            //=====
            s_Rate = grd_List_View_OF.GetRowCellValue(grd_List_View_OF.FocusedRowHandle, "s_rate").ToString();
            if (s_Rate == "") s_Rate = "0";
            
            //=====
            s_Quantity = grd_List_View_OF.GetRowCellValue(grd_List_View_OF.FocusedRowHandle, "s_quantity").ToString();
            if (s_Quantity == "") s_Quantity = "0";

            if (e.Column.FieldName == "s_rate")
            {
                grd_List_View_OF.SetRowCellValue(grd_List_View_OF.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(txt_Exc_Rate.Text.Trim()) * Double.Parse(s_Quantity)));
            }

            if (e.Column.FieldName == "s_quantity")
            {
                grd_List_View_OF.SetRowCellValue(grd_List_View_OF.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(txt_Exc_Rate.Text.Trim()) * Double.Parse(s_Quantity)));
            }
        }

        private void grd_List_View_PC_CellValueChanged(object sender, DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e)
        {
            string s_Rate = "", s_Quantity = "";

            //=====
            s_Rate = grd_List_View_PC.GetRowCellValue(grd_List_View_PC.FocusedRowHandle, "s_rate").ToString();
            if (s_Rate == "") s_Rate = "0";

            //=====
            s_Quantity = grd_List_View_PC.GetRowCellValue(grd_List_View_PC.FocusedRowHandle, "s_quantity").ToString();
            if (s_Quantity == "") s_Quantity = "0";

            if (e.Column.FieldName == "s_rate")
            {
                grd_List_View_PC.SetRowCellValue(grd_List_View_PC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }

            if (e.Column.FieldName == "s_quantity")
            {
                grd_List_View_PC.SetRowCellValue(grd_List_View_PC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }
        }

        private void grd_List_View_LC_CellValueChanged(object sender, DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e)
        {
            string s_Rate = "", s_Quantity = "";

            //=====
            s_Rate = grd_List_View_LC.GetRowCellValue(grd_List_View_LC.FocusedRowHandle, "s_rate").ToString();
            if (s_Rate == "") s_Rate = "0";

            //=====
            s_Quantity = grd_List_View_LC.GetRowCellValue(grd_List_View_LC.FocusedRowHandle, "s_quantity").ToString();
            if (s_Quantity == "") s_Quantity = "0";

            if (e.Column.FieldName == "s_rate")
            {
                grd_List_View_LC.SetRowCellValue(grd_List_View_LC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }

            if (e.Column.FieldName == "s_quantity")
            {
                grd_List_View_LC.SetRowCellValue(grd_List_View_LC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }
        }

        private void grd_List_View_OC_CellValueChanged(object sender, DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e)
        {
            string s_Rate = "", s_Quantity = "";

            //=====
            s_Rate = grd_List_View_OC.GetRowCellValue(grd_List_View_OC.FocusedRowHandle, "s_rate").ToString();
            if (s_Rate == "") s_Rate = "0";

            //=====
            s_Quantity = grd_List_View_OC.GetRowCellValue(grd_List_View_OC.FocusedRowHandle, "s_quantity").ToString();
            if (s_Quantity == "") s_Quantity = "0";

            if (e.Column.FieldName == "s_rate")
            {
                grd_List_View_OC.SetRowCellValue(grd_List_View_OC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }

            if (e.Column.FieldName == "s_quantity")
            {
                grd_List_View_OC.SetRowCellValue(grd_List_View_OC.FocusedRowHandle, "s_amount", (Double.Parse(s_Rate) * Double.Parse(s_Quantity)));
            }
        }

        // ===== Form Clear
        private void form_Clear()
        {
            //=====
            cbo_Status.Text = "FILING";
            txt_Subject.Text = "";
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            pop_PIC.Text = "";
            txt_PIC_Name.Text = "";
            pop_Item_Code.Text = "";
            txt_Item_Name.Text = "";
            dtm_Exc_Date.Text = "";
            txt_Curr.Text = "";
            txt_Exc_Rate.Text = "";
            dtm_Write.Text = "";
            txt_Sales_No.Text = "";
            mem_Feedback.Text = "";
            mem_Remark.Text = "";
            pop_POL_ID.Text = "";
            txt_POL_Name.Text = "";
            pop_POD_ID.Text = "";
            txt_POD_Name.Text = "";
            txt_Liner_Code.Text = "";
            txt_Liner_Name.Text = "";

            //=====
            pop_Customs.Text = "";
            txt_Customs_Name.Text = "";
            pop_Insurance.Text = "";
            txt_Insurance_Name.Text = "";
            pop_Truck.Text = "";
            txt_Truck_Name.Text = "";
            txt_Packing_Comp.Text = "";
            txt_CFS_Comp.Text = "";

            chk_Customs.Checked = false;
            chk_Truck_Arrange.Checked = false;
            chk_Insurance.Checked = false;
            chk_Doc_Create.Checked = false;
            chk_Packing.Checked = false;
            chk_cfs.Checked = false;
            chk_M_Booking.Checked = false;
            chk_M_Pre_Alert.Checked = false;
            chk_M_Arrival_Notics.Checked = false;
            chk_M_DO.Checked = false;
            chk_M_SSR_Report.Checked = false;

        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            popupMenu1.ShowPopup(Control.MousePosition);
        }

        private void pop_Insurance_Properties_Popup(object sender, EventArgs e)
        {
            dt_Cust_Type = f_co_customer.get_Customer_Liner("I");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_Cust_Type;

            lbl_Title.Text = "[ INSURANCE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Truck_Properties_Popup(object sender, EventArgs e)
        {
            dt_Cust_Type = f_co_customer.get_Customer_Liner("T");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_Cust_Type;

            lbl_Title.Text = "[ TRUCK CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Customs_Properties_Popup(object sender, EventArgs e)
        {
            dt_Cust_Type = f_co_customer.get_Customer_Liner("E");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_Cust_Type;

            lbl_Title.Text = "[ CUSTOMS CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Customs_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Customs.Properties.PopupControl = pop_Help1;
        }

        private void pop_Insurance_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Insurance.Properties.PopupControl = pop_Help1;
        }

        private void pop_Truck_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Truck.Properties.PopupControl = pop_Help1;
        }

        private void pop_Customs_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Customs.Text == "")
            {
                //pop_Customs.Focus();
                txt_Customs_Name.Text = "";
                return;
            }

            dt_Cust_Type = f_co_customer.get_Customer_Liner(pop_Customs.Text.Trim(), "E");
            if (dt_Cust_Type.Rows.Count > 0)
            {
                txt_Customs_Name.Text = dt_Cust_Type.Rows[0]["CUST_KNAME"].ToString().Trim();
                //pop_POD.Focus();
            }
            else
            {
                XtraMessageBox.Show("Customs Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Customs_Name.Text = "";
                pop_Customs.Text = "";
                pop_Customs.Focus();
            }
            dt_Cust_Type.Dispose();
        }

        private void pop_Insurance_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Insurance.Text == "")
            {
                //pop_Insurance.Focus();
                txt_Insurance_Name.Text = "";
                return;
            }

            dt_Cust_Type = f_co_customer.get_Customer_Liner(pop_Insurance.Text.Trim(), "I");
            if (dt_Cust_Type.Rows.Count > 0)
            {
                txt_Insurance_Name.Text = dt_Cust_Type.Rows[0]["CUST_KNAME"].ToString().Trim();
                //pop_POD.Focus();
            }
            else
            {
                XtraMessageBox.Show("Insurance Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Insurance_Name.Text = "";
                pop_Insurance.Text = "";
                pop_Insurance.Focus();
            }
            dt_Cust_Type.Dispose();
        }

        private void pop_Truck_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Truck.Text == "")
            {
                //pop_Truck.Focus();
                txt_Truck_Name.Text = "";
                return;
            }

            dt_Cust_Type = f_co_customer.get_Customer_Liner(pop_Truck.Text.Trim(), "T");
            if (dt_Cust_Type.Rows.Count > 0)
            {
                txt_Truck_Name.Text = dt_Cust_Type.Rows[0]["CUST_KNAME"].ToString().Trim();
                //pop_POD.Focus();
            }
            else
            {
                XtraMessageBox.Show("Truck Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Truck_Name.Text = "";
                pop_Truck.Text = "";
                pop_Truck.Focus();
            }
            dt_Cust_Type.Dispose();
        }

        private void search_Cust_4(string sArg_Cust_ID)
        {
            dt_Cust4 = f_co_cust_4.get_Full_Cust4(sArg_Cust_ID.Trim());

            //=====
            if (dt_Cust4.Rows.Count > 0)
            {
                //=====
                string sChk_Customs = null, sChk_Truck = null;
                string sChk_Insurance = null, sChk_Doc = null;
                string sChk_Packing = null, sChk_CFS = null;
                string sChk_M_Booking = null, sChk_M_PreAlret = null, sChk_M_Arrival = null;
                string sChk_M_DO = null, sChk_M_SSR_Report = null;

                sChk_Customs = dt_Cust4.Rows[0]["CUSTOMS_CHK"].ToString().Trim();
                pop_Customs.Text = dt_Cust4.Rows[0]["CUSTOMS"].ToString().Trim();
                txt_Customs_Name.Text = dt_Cust4.Rows[0]["CUSTOMS_COMP"].ToString().Trim();
                sChk_Truck = dt_Cust4.Rows[0]["TRUCK_CHK"].ToString().Trim();
                pop_Truck.Text = dt_Cust4.Rows[0]["TRUCK"].ToString().Trim();
                txt_Truck_Name.Text = dt_Cust4.Rows[0]["TRUCK_COMP"].ToString().Trim();
                sChk_Insurance = dt_Cust4.Rows[0]["INSU_CHK"].ToString().Trim();
                pop_Insurance.Text = dt_Cust4.Rows[0]["INSU"].ToString().Trim();
                txt_Insurance_Name.Text = dt_Cust4.Rows[0]["INSU_COMP"].ToString().Trim();
                sChk_Doc = dt_Cust4.Rows[0]["DOC_CHK"].ToString().Trim();
                sChk_Packing = dt_Cust4.Rows[0]["PACKING_CHK"].ToString().Trim();
                txt_Packing_Comp.Text = dt_Cust4.Rows[0]["PACKING_COMP"].ToString().Trim();
                sChk_CFS = dt_Cust4.Rows[0]["CFS_CHK"].ToString().Trim();
                txt_CFS_Comp.Text = dt_Cust4.Rows[0]["CFS_COMP"].ToString().Trim();
                sChk_M_Booking = dt_Cust4.Rows[0]["MAIL_0_CHK"].ToString().Trim();
                sChk_M_PreAlret = dt_Cust4.Rows[0]["MAIL_1_CHK"].ToString().Trim();
                sChk_M_Arrival = dt_Cust4.Rows[0]["MAIL_2_CHK"].ToString().Trim();
                sChk_M_DO = dt_Cust4.Rows[0]["MAIL_3_CHK"].ToString().Trim();
                sChk_M_SSR_Report = dt_Cust4.Rows[0]["MAIL_4_CHK"].ToString().Trim();

                if (sChk_Customs == "Y") chk_Customs.Checked = true;
                if (sChk_Truck == "Y") chk_Truck_Arrange.Checked = true;
                if (sChk_Insurance == "Y") chk_Insurance.Checked = true;
                if (sChk_Doc == "Y") chk_Doc_Create.Checked = true;
                if (sChk_Packing == "Y") chk_Packing.Checked = true;
                if (sChk_CFS == "Y") chk_cfs.Checked = true;
                if (sChk_M_Booking == "Y") chk_M_Booking.Checked = true;
                if (sChk_M_PreAlret == "Y") chk_M_Pre_Alert.Checked = true;
                if (sChk_M_Arrival == "Y") chk_M_Arrival_Notics.Checked = true;
                if (sChk_M_DO == "Y") chk_M_DO.Checked = true;
                if (sChk_M_SSR_Report == "Y") chk_M_SSR_Report.Checked = true;
            }
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            panelControl2.Visible = false;
        }

        private void cmd_Apply_Click(object sender, EventArgs e)
        {
            //=====
            string sLiner_Code, sLiner_Name, sPOL_Code, sPOL_Name, sPOD_Code, sPOD_Name;
            string sB20FT = null, sB40FT = null, sB40HC = null;
            string sSeq = null;
            string[] sCntr_Type = { "20FT", "40FT", "40HC" };
            int iRowHandle_1, iRowHandle_2;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            sPOL_Code = pop_POL_ID.Text.Trim();
            sPOL_Name = txt_POL_Name.Text.Trim();
            sPOD_Code = pop_POD_ID.Text.Trim();
            sPOD_Name = txt_POD_Name.Text.Trim();

            iRowHandle_1 = grd_List_View.FocusedRowHandle;

            if (iRowHandle_1 >= 0)
            {
                if (!grd_List_View.IsEmpty)
                {
                    //======
                    sLiner_Code = grd_List_View.GetRowCellValue(iRowHandle_1, "liner_id").ToString();
                    sLiner_Name = grd_List_View.GetRowCellValue(iRowHandle_1, "liner_name").ToString();
                    sB20FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_20ft").ToString();
                    sB40FT = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40ft").ToString();
                    sB40HC = grd_List_View.GetRowCellValue(iRowHandle_1, "cntr_40hc").ToString();

                    //=====
                    txt_Liner_Code.Text = sLiner_Code.Trim();
                    txt_Liner_Name.Text = sLiner_Name.Trim();

                    for (int i = 0; i < 3; i++)
                    {
                        sSeq = (grd_List_View_OF.DataRowCount + 1).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("0");

                        grd_List_View_OF.AddNewRow();

                        iRowHandle_2 = grd_List_View_OF.GetRowHandle(grd_List_View_OF.DataRowCount);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "seq", sSeq);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_code", sPOL_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pol_name", sPOL_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_code", sPOD_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "pod_name", sPOD_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "liner_code", sLiner_Code);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "liner_name", sLiner_Name);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "cntr_type", sCntr_Type[i]);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "o_rate", sB20FT);
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_rate", "");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_quantity", "");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_unit", "CNTR");
                        grd_List_View_OF.SetRowCellValue(iRowHandle_2, "s_amount", "");
                    }

                }
            }

            //=====
            grd_List_OF.RefreshDataSource();
            grd_List_View_OF.RefreshData();
            Application.DoEvents();

            //===== Clear
            //pop_POL_ID.Text = ""; txt_POL_Name.Text = "";
            //pop_POD_ID.Text = ""; txt_POD_Name.Text = "";

            Cursor.Current = Cursors.Default;

            panelControl2.Visible = false;
            dtm_Exc_Date.Focus();
        }

        private void bar_Print_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            GridView[] Arr_Grid_View = { grd_List_View_OF, grd_List_View_PC, grd_List_View_LC, grd_List_View_OC };
            string sTotal_Amount = "";
            double dTotal_Amount = 0.0;


            for (int j = 0; j < 4; j++)
            {
                for (int i = 0; i < Arr_Grid_View[j].DataRowCount; i++)
                {
                    if (Arr_Grid_View[j].GetRowCellValue(i, "s_amount").ToString() != "")
                        dTotal_Amount += Double.Parse(Arr_Grid_View[j].GetRowCellValue(i, "s_amount").ToString());
                }
            }

            sTotal_Amount = string.Format("{0:#,###}", dTotal_Amount);

            //=====
            Quotation2_FCL Quo2_FCL = new Quotation2_FCL();

            grd_List_View_OF.Columns[1].Visible = false;
            grd_List_View_OF.Bands[1].Visible = false;
            grd_List_View_OF.ColumnPanelRowHeight = 20;

            grd_List_View_PC.Columns[2].Visible = false;
            grd_List_View_PC.Bands[1].Visible = false;
            grd_List_View_PC.ColumnPanelRowHeight = 20;

            grd_List_View_LC.Columns[2].Visible = false;
            grd_List_View_LC.Bands[1].Visible = false;
            grd_List_View_LC.ColumnPanelRowHeight = 20;

            grd_List_View_OC.Columns[2].Visible = false;
            grd_List_View_OC.Bands[1].Visible = false;
            grd_List_View_OC.ColumnPanelRowHeight = 20;

            Quo2_FCL.grd_OF = grd_List_OF;
            Quo2_FCL.grd_PC = grd_List_PC;
            Quo2_FCL.grd_LC = grd_List_LC;
            Quo2_FCL.grd_OC = grd_List_OC;

            Quo2_FCL.xr_Receiver.Text = txt_Cust_Name.Text.Trim();
            Quo2_FCL.xr_Subject.Text = txt_Subject.Text.Trim();
            Quo2_FCL.xr_Sender.Text = "  포맨해운항공 " + Common.comVarUser_K_Name.Trim();

            Quo2_FCL.xr_Ex_Change.Text = txt_Exc_Rate.Text.Trim();
            Quo2_FCL.xr_POL_POD.Text = "[ " + txt_POL_Name.Text.Trim() + " - " + txt_POD_Name.Text.Trim() + " ]";

            Quo2_FCL.xr_Total_Amount.Text = sTotal_Amount;

            ReportPrintTool printTool = new ReportPrintTool(Quo2_FCL);

            printTool.ShowPreviewDialog();

            grd_List_View_OF.Columns[1].Visible = true;
            grd_List_View_OF.Bands[1].Visible = true;
            grd_List_View_OF.ColumnPanelRowHeight = 30;

            grd_List_View_PC.Columns[2].Visible = true;
            grd_List_View_PC.Bands[1].Visible = true;
            grd_List_View_PC.ColumnPanelRowHeight = 30;

            grd_List_View_LC.Columns[2].Visible = true;
            grd_List_View_LC.Bands[1].Visible = true;
            grd_List_View_LC.ColumnPanelRowHeight = 30;

            grd_List_View_OC.Columns[2].Visible = true;
            grd_List_View_OC.Bands[1].Visible = true;
            grd_List_View_OC.ColumnPanelRowHeight = 30;
        }

        private void bar_Request_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            //=====
            GridView[] Arr_Grid_View = { grd_List_View_OF, grd_List_View_PC, grd_List_View_LC, grd_List_View_OC };
            string sTotal_Amount = "";
            double dTotal_Amount = 0.0;


            //======
            string sCustoms_CHK = "", sTruck_CHK = "", sInsu_CHK = "", sDOC_CHK = "", sPacking_CHK = "", sCFS_CHK = "";
            string sMAIL_0_CHK = "", sMAIL_1_CHK = "", sMAIL_2_CHK = "", sMAIL_3_CHK = "", sMAIL_4_CHK = "";

            if (chk_Customs.Checked == true) sCustoms_CHK = "Y";
            if (chk_Truck_Arrange.Checked == true) sTruck_CHK = "Y";
            if (chk_Insurance.Checked == true) sInsu_CHK = "Y";
            if (chk_Doc_Create.Checked == true) sDOC_CHK = "Y";
            if (chk_Packing.Checked == true) sPacking_CHK = "Y";
            if (chk_cfs.Checked == true) sCFS_CHK = "Y";
            if (chk_M_Booking.Checked == true) sMAIL_0_CHK = "Y";
            if (chk_M_Pre_Alert.Checked == true) sMAIL_1_CHK = "Y";
            if (chk_M_Arrival_Notics.Checked == true) sMAIL_2_CHK = "Y";
            if (chk_M_DO.Checked == true) sMAIL_3_CHK = "Y";
            if (chk_M_SSR_Report.Checked == true) sMAIL_4_CHK = "Y";

            //=====
            for (int j = 0; j < 4; j++)
            {
                for (int i = 0; i < Arr_Grid_View[j].DataRowCount; i++)
                {
                    if (Arr_Grid_View[j].GetRowCellValue(i, "s_amount").ToString() != "")
                        dTotal_Amount += Double.Parse(Arr_Grid_View[j].GetRowCellValue(i, "s_amount").ToString());
                }
            }

            sTotal_Amount = string.Format("{0:#,###}", dTotal_Amount);

            //=====
            Quotation2_FCL Quo2_FCL = new Quotation2_FCL();
            ReportPrintTool printTool = new ReportPrintTool(Quo2_FCL);
            Quotation2_FCL_WORK Quo2_FCL_WORK = new Quotation2_FCL_WORK();

            grd_List_View_OF.Columns[1].Visible = false;
            grd_List_View_OF.Bands[1].Visible = false;
            grd_List_View_OF.ColumnPanelRowHeight = 20;

            grd_List_View_PC.Columns[2].Visible = false;
            grd_List_View_PC.Bands[1].Visible = false;
            grd_List_View_PC.ColumnPanelRowHeight = 20;

            grd_List_View_LC.Columns[2].Visible = false;
            grd_List_View_LC.Bands[1].Visible = false;
            grd_List_View_LC.ColumnPanelRowHeight = 20;

            grd_List_View_OC.Columns[2].Visible = false;
            grd_List_View_OC.Bands[1].Visible = false;
            grd_List_View_OC.ColumnPanelRowHeight = 20;

            Quo2_FCL.grd_OF = grd_List_OF;
            Quo2_FCL.grd_PC = grd_List_PC;
            Quo2_FCL.grd_LC = grd_List_LC;
            Quo2_FCL.grd_OC = grd_List_OC;

            Quo2_FCL.xr_Receiver.Text = txt_Cust_Name.Text.Trim();
            Quo2_FCL.xr_Subject.Text = txt_Subject.Text.Trim();
            Quo2_FCL.xr_Sender.Text = "  포맨해운항공 " + Common.comVarUser_K_Name.Trim();

            Quo2_FCL.xr_Ex_Change.Text = txt_Exc_Rate.Text.Trim();
            Quo2_FCL.xr_POL_POD.Text = "[ " + txt_POL_Name.Text.Trim() + " - " + txt_POD_Name.Text.Trim() + " ]";

            Quo2_FCL.xr_Total_Amount.Text = sTotal_Amount;
            
            Quo2_FCL.CreateDocument();

            //=====
            Quo2_FCL_WORK.xr_Receiver.Text = txt_Cust_Name.Text.Trim();
            Quo2_FCL_WORK.xr_Subject.Text = txt_Subject.Text.Trim();
            Quo2_FCL_WORK.xr_Sender.Text = "  포맨해운항공 " + Common.comVarUser_K_Name.Trim();

            Quo2_FCL_WORK.xr_Ex_Change.Text = txt_Exc_Rate.Text.Trim();

            //=====
            Quo2_FCL_WORK.xr_Customs_CHK.Text = sCustoms_CHK;
            Quo2_FCL_WORK.xr_Customs_Comp.Text = txt_Customs_Name.Text.Trim();
            Quo2_FCL_WORK.xr_Insu_CHK.Text = sInsu_CHK;
            Quo2_FCL_WORK.xr_Insu_Comp.Text = txt_Insurance_Name.Text.Trim();
            Quo2_FCL_WORK.xr_Packing_CHK.Text = sPacking_CHK;
            Quo2_FCL_WORK.xr_Packing_Comp.Text = txt_Packing_Comp.Text.Trim();
            Quo2_FCL_WORK.xr_Truck_CHK.Text = sTruck_CHK;
            Quo2_FCL_WORK.xr_Truck_Comp.Text = txt_Truck_Name.Text.Trim();
            Quo2_FCL_WORK.xr_CFS_CHK.Text = sCFS_CHK;
            Quo2_FCL_WORK.xr_CFS_Comp.Text = txt_CFS_Comp.Text.Trim();
            Quo2_FCL_WORK.xr_Document_CHK.Text = sDOC_CHK;
            Quo2_FCL_WORK.xr_Mail_0_CHK.Text = sMAIL_0_CHK;
            Quo2_FCL_WORK.xr_Mail_1_CHK.Text = sMAIL_1_CHK;
            Quo2_FCL_WORK.xr_Mail_2_CHK.Text = sMAIL_2_CHK;
            Quo2_FCL_WORK.xr_Mail_3_CHK.Text = sMAIL_3_CHK;
            Quo2_FCL_WORK.xr_Mail_4_CHK.Text = sMAIL_4_CHK;

            //=====
            Quo2_FCL_WORK.CreateDocument();
            Quo2_FCL.Pages.AddRange(Quo2_FCL_WORK.Pages);

            printTool.PrintingSystem.ContinuousPageNumbering = true;
            printTool.ShowPreview();

            grd_List_View_OF.Columns[1].Visible = true;
            grd_List_View_OF.Bands[1].Visible = true;
            grd_List_View_OF.ColumnPanelRowHeight = 30;

            grd_List_View_PC.Columns[2].Visible = true;
            grd_List_View_PC.Bands[1].Visible = true;
            grd_List_View_PC.ColumnPanelRowHeight = 30;

            grd_List_View_LC.Columns[2].Visible = true;
            grd_List_View_LC.Bands[1].Visible = true;
            grd_List_View_LC.ColumnPanelRowHeight = 30;

            grd_List_View_OC.Columns[2].Visible = true;
            grd_List_View_OC.Bands[1].Visible = true;
            grd_List_View_OC.ColumnPanelRowHeight = 30;
          
        }

        private void txt_Curr_Leave(object sender, EventArgs e)
        {
            //=====
            txt_Exc_Rate.Text = get_ExChange(txt_Curr.Text.Trim());
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

    }
}