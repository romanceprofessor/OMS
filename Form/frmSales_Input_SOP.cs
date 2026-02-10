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

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmSales_Input_SOP : DevExpress.XtraEditors.XtraForm
    {
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;


        public frmSales_Input_SOP()
        {
            InitializeComponent();

            //==== 초기화
            grd_FRT.DataSource = CreateTable(); 
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("FRT_NAME", typeof(string));
            _tbl.Columns.Add("FRT_CODE", typeof(string));
            _tbl.Columns.Add("B_CURR", typeof(string));
            _tbl.Columns.Add("BUYING", typeof(string));
            _tbl.Columns.Add("S_CURR", typeof(string));
            _tbl.Columns.Add("SELLING", typeof(string));
            _tbl.Columns.Add("UNIT", typeof(string));

            return _tbl;
        }

        private void clear_Freight(string sArg_Ship_Type)
        {
            //=====
            _tbl.Clear();
            cbo_FRT_Name.Properties.Items.Clear();

            cbo_FRT_Name.Text = "";
            txt_FRT_Code.Text = "";
            cbo_B_CURR.Text = "";
            txt_Buying.Text = "";
            cbo_S_CURR.Text = "";
            txt_Selling.Text = "";
            cbo_FRT_Unit.Text = "";

            //=====
            dr_1 = f_om_basic_freight.get_Basic_Freight(sArg_Ship_Type);
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    cbo_FRT_Name.Properties.Items.Add(dr_1["FRT_NAME"].ToString());
                }
            }
            dr_1.Close();

            //dr_1 = f_om_basic_freight.get_Basic_Freight(sArg_Ship_Type);
            //if (dr_1.HasRows)
            //{
            //    //=====
            //    while (dr_1.Read())
            //    {
            //        //=====
            //        grd_FRT_View.AddNewRow();
            //        iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);
            //        if (grd_FRT_View.IsNewItemRow(iRowHandle))
            //        {
            //            //=====
            //            grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[0], dr_1["FRT_NAME"].ToString().Trim());
            //            grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[1], dr_1["FRT_CODE"].ToString().Trim());
            //        }
            //    }
            //}
            //dr_1.Close();

            //grd_FRT_View.RefreshData();
            //Application.DoEvents();
        }

        public void search_Sales_SOP(string sArg_Sales_No)
        {
            SqlDataReader dr_1;
            string sWT = null, S_Method = null ;

            dr_1 = f_om_sales_sop.get_Sales_SOP(sArg_Sales_No);

            if (dr_1.HasRows)
            {
                dr_1.Read();

                switch (dr_1["ship_type"].ToString().Trim())
                {
                    case "OE": S_Method = "Ocean Export"; break;
                    case "OI": S_Method = "Ocean Import"; break;
                    case "TT": S_Method = "Triangle"; break;
                    case "AE": S_Method = "Air Export"; break;
                    case "AI": S_Method = "Air Import"; break;
                    default: S_Method = ""; break;
                }

                txt_Cust_Code.Text = dr_1["cust_id"].ToString();
                txt_Cust_Name.Text = dr_1["cust_name"].ToString();
                pop_K_Company.Text = dr_1["k_company_code"].ToString().Trim();
                txt_K_Company.Text = dr_1["k_company_name"].ToString();
                pop_K_Company_PIC.Text = dr_1["k_company_pic_code"].ToString().Trim();
                txt_K_Company_PIC.Text = dr_1["k_company_pic_name"].ToString();
                txt_Cnee.Text = dr_1["cnee"].ToString();
                pop_M_Cnee.Text = dr_1["m_cnee_code"].ToString().Trim();
                txt_M_Cnee.Text = dr_1["m_cnee_name"].ToString();
                cbo_Mode.Text = dr_1["mode"].ToString();
                txt_Ship_Type.Text = S_Method;
                pop_POL.Text = dr_1["pol_code"].ToString().Trim();
                txt_POL.Text = dr_1["pol_name"].ToString();
                pop_POD.Text = dr_1["pod_code"].ToString().Trim();
                txt_POD.Text = dr_1["pod_name"].ToString();
                pop_Liner_Carr_Co.Text = dr_1["liner_carr_coload_code"].ToString().Trim();
                txt_Liner_Carr_Co.Text = dr_1["liner_carr_coload_name"].ToString();
                cbo_Incoterms.Text = dr_1["incoterms"].ToString();
                txt_Vol.Text = dr_1["vol"].ToString();

                sWT = dr_1["wt"].ToString();
                if (sWT != "")
                {
                    if (char.IsDigit(sWT, 0))
                        sWT = string.Format("{0:#,##0.##}", double.Parse(sWT));
                }
                txt_WT.Text = sWT;

                txt_N_Rate.Text = dr_1["n_rate"].ToString();
                txt_O_Rate.Text = dr_1["o_rate"].ToString();
                txt_Profit_Share.Text = dr_1["profit"].ToString();
                txt_Request_Item_1.Text = dr_1["req1"].ToString();
                txt_Request_Item_2.Text = dr_1["req2"].ToString();
            }
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;
            string sChk = null;

            if (txt_Sales_No.Text.Trim() == "" || txt_Cust_Code.Text.Trim() == "" || txt_Cust_Name.Text.Trim() == "" ||
                pop_K_Company.Text.Trim() == "" || txt_K_Company.Text.Trim() == "" || cbo_Mode.Text.Trim() == "" ||
                pop_POL.Text.Trim() == "" || txt_POL.Text.Trim() == "" || pop_POD.Text.Trim() == "" || txt_POD.Text.Trim() == "" 
                || cbo_Incoterms.Text.Trim() == "")
                return;

            

            sChk = f_om_sales_sop.check_Data(txt_Sales_No.Text.Trim());

            if (sChk == "N")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                // SAVE 
                sResult = f_om_sales_sop.save_Sales_SOP(this, lab_Ship_Method.Text.Trim());
                sResult = f_om_sales_detail.update_Sales_Detail_Transition(txt_Cust_Code.Text.Trim(), txt_Sales_No.Text.Trim(), "Y");

                //===== Save Booking Freight (Grid Table) 
                freight_Save(txt_Sales_No.Text.Trim());
                Application.DoEvents();

                for (int i = 0; i < lst_Sales_No.Items.Count;i++)
                {
                    sChk = f_om_sales_sop.check_Data(lst_Sales_No.Items[i].ToString().Trim());

                    if (sChk == "N")
                    {
                        sResult = f_om_sales_sop.save_Other_Sales_SOP(this, lst_Sales_No.Items[i].ToString().Trim(), lab_Ship_Method.Text.Trim());
                        sResult = f_om_sales_detail.update_Sales_Detail_Transition(txt_Cust_Code.Text.Trim(), lst_Sales_No.Items[i].ToString().Trim(), "Y");
                    }
                    else
                    {
                        sResult = f_om_sales_sop.update_Other_Sales_SOP(this, lst_Sales_No.Items[i].ToString().Trim(), lab_Ship_Method.Text.Trim());
                    }

                    //===== Save Booking Freight (Grid Table) 
                    freight_Save(lst_Sales_No.Items[i].ToString().Trim());
                    Application.DoEvents();
                }

                Form_Clear();
                Application.DoEvents();
                search_Sales_SOP(txt_Sales_No.Text.Trim());
                Application.DoEvents();
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to update it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                // UPDATE
                sResult = f_om_sales_sop.update_Sales_SOP(this, lab_Ship_Method.Text.Trim());

                //===== Save Booking Freight (Grid Table) 
                freight_Save(txt_Sales_No.Text.Trim());
                Application.DoEvents();

                //  
                for (int i = 0; i < lst_Sales_No.Items.Count; i++)
                {
                    sChk = f_om_sales_sop.check_Data(lst_Sales_No.Items[i].ToString().Trim());

                    if (sChk == "N")
                    {
                        sResult = f_om_sales_sop.save_Other_Sales_SOP(this, lst_Sales_No.Items[i].ToString().Trim(), lab_Ship_Method.Text.Trim());
                        sResult = f_om_sales_detail.update_Sales_Detail_Transition(txt_Cust_Code.Text.Trim(), lst_Sales_No.Items[i].ToString().Trim(), "Y");
                    }
                    else
                    {
                        sResult = f_om_sales_sop.update_Other_Sales_SOP(this, lst_Sales_No.Items[i].ToString().Trim(), lab_Ship_Method.Text.Trim());
                    }

                    //===== Save Booking Freight (Grid Table) 
                    freight_Save(lst_Sales_No.Items[i].ToString().Trim());
                    Application.DoEvents();
                }

                Form_Clear();
                Application.DoEvents();
                search_Sales_SOP(txt_Sales_No.Text.Trim());
                Application.DoEvents();
                
            }
        }

        private void freight_Save(string sArg_sSet_No)
        {
            //=====
            string sResult, sFRT_Name, sFRT_Code, sB_Currency, sBuying_Charge, sS_Currency, sSelling_Charge, sUnit, sSeq;

            //=====
            sResult = f_om_sales_frt.delete_Sales_frt(sArg_sSet_No);     //===== 일단은 같은 Booking No 지우고

            for (int i = 0; i <= grd_FRT_View.DataRowCount - 1; i++)
            {
                sFRT_Code = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["FRT_CODE"]).ToString().Trim();
                sFRT_Name = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["FRT_NAME"]).ToString().Trim();

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["B_CURR"]) != null)
                    sB_Currency = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["B_CURR"]).ToString().Trim();
                else
                    sB_Currency = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["BUYING"]) != null)
                    sBuying_Charge = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["BUYING"]).ToString().Trim();
                else
                    sBuying_Charge = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["S_CURR"]) != null)
                    sS_Currency = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["S_CURR"]).ToString().Trim();
                else
                    sS_Currency = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["SELLING"]) != null)
                    sSelling_Charge = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["SELLING"]).ToString().Trim();
                else
                    sSelling_Charge = "";

                if (grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["UNIT"]) != null)
                    sUnit = grd_FRT_View.GetRowCellValue(i, grd_FRT_View.Columns["UNIT"]).ToString().Trim();
                else
                    sUnit = "";

                if (sBuying_Charge != "" || sSelling_Charge != "")
                {
                    sSeq = (i + 1).ToString("00");
                    sResult = f_om_sales_frt.save_Sales_frt(sArg_sSet_No, sFRT_Code, sFRT_Name, sSeq, sB_Currency, sBuying_Charge, sS_Currency, sSelling_Charge, sUnit);
                }
            }
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = null;

            if (txt_Cust_Code.Text.Trim() == "" || txt_Cust_Name.Text.Trim() == "" || txt_Sales_No.Text.Trim() == "")
                return;

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            sResult = f_om_sales_sop.delete_Sales_SOP(txt_Sales_No.Text.Trim());
            sResult = f_om_sales_detail.update_Sales_Detail_Transition(txt_Cust_Code.Text.Trim(), txt_Sales_No.Text.Trim(), "");

            Form_Clear();
        }

        private void Form_Clear()
        {
            pop_K_Company.Text = "";
            txt_K_Company.Text = "";
            pop_K_Company_PIC.Text = "";
            txt_K_Company_PIC.Text = "";
            txt_Cnee.Text = "";
            pop_M_Cnee.Text = "";
            txt_M_Cnee.Text = "";
            cbo_Mode.Text = "";
            pop_POL.Text = "";
            txt_POL.Text = "";
            pop_POD.Text = "";
            txt_POD.Text = "";
            pop_Liner_Carr_Co.Text = "";
            txt_Liner_Carr_Co.Text = "";
            cbo_Incoterms.Text = "";
            txt_Vol.Text = "";
            txt_WT.Text = "";
            txt_N_Rate.Text = "";
            txt_O_Rate.Text = "";
            txt_Profit_Share.Text = "";
            txt_Request_Item_1.Text = "";
            txt_Request_Item_2.Text = "";
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_K_Company.ClosePopup();
            pop_K_Company_PIC.ClosePopup();
            pop_M_Cnee.ClosePopup();
            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Liner_Carr_Co.ClosePopup();

            //=====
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
                    case "[ CUSTOMER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ MASTER CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ LINER/CARRIER/CO-LOADER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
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
                case "[ CUSTOMER CODE ]": { pop_K_Company.Text = sCode; break; }
                case "[ CUSTOMER PIC CODE ]": { pop_K_Company_PIC.Text = sCode; break; }
                case "[ MASTER CNEE CODE ]": { pop_M_Cnee.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ POL AIR PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD AIR PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ LINER/CARRIER/CO-LOADER CODE ]": { pop_Liner_Carr_Co.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void pop_K_Company_Popup(object sender, EventArgs e)
        {
            //=====
            //dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            dt_1 = f_co_customer.get_Customer();
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_K_Company_Enter(object sender, EventArgs e)
        {
            //=====
            pop_K_Company.Properties.PopupControl = pop_Help1;
        }

        private void pop_K_Company_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_K_Company.Text == "")
            {
                txt_K_Company.Text = "";
                //txt_PIC_ID.Focus();
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_K_Company.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                if (dt_1.Rows[0]["CUST_ENAME"].ToString().Trim() != "")
                {
                    txt_K_Company.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                }
                else
                {
                    txt_K_Company.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                }

                if(pop_K_Company.Text.Trim()=="TEMPSHIP")
                {
                    txt_K_Company.Properties.ReadOnly = false;
                    txt_K_Company.Properties.Appearance.BackColor = Color.White;
                }
                else
                {
                    txt_K_Company.Properties.ReadOnly = true;
                    txt_K_Company.Properties.Appearance.BackColor = Color.FromArgb(224,224,224);
                }

                dt_1.Clear();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_K_Company.Text = "";
                pop_K_Company.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_K_Company_PIC_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_cust_1.get_Full_CUST1(pop_K_Company.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER PIC CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_K_Company_PIC_Enter(object sender, EventArgs e)
        {
            //=====
            pop_K_Company_PIC.Properties.PopupControl = pop_Help1;
        }

        private void pop_K_Company_PIC_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_K_Company_PIC.Text == "")
            {
                txt_K_Company_PIC.Text = "";
                //pop_Down.Focus();
                return;
            }

            //=====
            dt_1 = f_co_cust_1.get_SEQ_CUST1(pop_K_Company.Text.Trim(), pop_K_Company_PIC.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_K_Company_PIC.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
                //pop_Down.Focus();
            }
            else
            {
                XtraMessageBox.Show("PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_K_Company_PIC.Text = "";
                txt_K_Company_PIC.Text = "";
                //pop_UP.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_M_Cnee_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ MASTER CNEE CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_M_Cnee_Enter(object sender, EventArgs e)
        {
            //=====
            pop_M_Cnee.Properties.PopupControl = pop_Help1;
        }

        private void pop_M_Cnee_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_M_Cnee.Text == "")
            {
                txt_M_Cnee.Text = "";
                //txt_PIC_ID.Focus();
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_M_Cnee.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                if (dt_1.Rows[0]["CUST_ENAME"].ToString().Trim() != "")
                {
                    txt_M_Cnee.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                }
                else
                {
                    txt_M_Cnee.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                }

                dt_1.Clear();
            }
            else
            {
                XtraMessageBox.Show("Master CNEE Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_M_Cnee.Text = "";
                pop_M_Cnee.Focus();
            }
            dt_1.Dispose();
        }

        private void pop_POL_Properties_Popup_1(object sender, EventArgs e)
        {
            //=====
            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI" || lab_Ship_Method.Text == "TT")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POL SEA PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POL AIR PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "")
            {
                txt_POL.Text = "";
                //pop_POL.Focus();
                return;
            }

            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI" || lab_Ship_Method.Text == "TT")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    //txt_Vessel.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POL.Text = "";
                    txt_POL.Text = "";
                    //pop_POL.Focus();
                }

            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_POL.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    //txt_Vessel.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POL.Text = "";
                    txt_POL.Text = "";
                    //pop_POL.Focus();
                }

            }

            dt_1.Dispose();
        }

        private void pop_POD_Properties_Popup_1(object sender, EventArgs e)
        {
            //=====
            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI" || lab_Ship_Method.Text == "TT")
            {
                dt_1 = f_co_sea_port.get_SEA_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POD SEA PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port();
                grd_Help1_View.Columns[0].FieldName = "port_id";
                grd_Help1_View.Columns[1].FieldName = "port_name";
                grd_Help1.DataSource = dt_1;

                lbl_Title.Text = "[ POD AIR PORT CODE ]";
                txt_DESC.Text = "";
                txt_DESC.Focus();
            }
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "")
            {
                txt_POD.Text = "";
                //pop_POL.Focus();
                return;
            }

            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI" || lab_Ship_Method.Text == "TT")
            {
                dt_1 = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    //txt_Vessel.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POD.Text = "";
                    txt_POD.Text = "";
                    //pop_POL.Focus();
                }

            }
            else
            {
                dt_1 = f_co_air_port.get_AIR_Port(pop_POD.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();

                    //txt_Vessel.Focus();
                }
                else
                {
                    XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    pop_POD.Text = "";
                    txt_POD.Text = "";
                    //pop_POL.Focus();
                }

            }

            dt_1.Dispose();
        }

        private void pop_Liner_Carr_Co_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI" || lab_Ship_Method.Text == "TT")
            {
                dt_1 = f_co_customer.get_Customer("CODE", "LINER");
            }
            else if (lab_Ship_Method.Text == "AE" || lab_Ship_Method.Text == "AI")
            {
                dt_1 = f_co_customer.get_Customer("CODE", "CARRIER");
            }
            else
            {
                dt_1 = f_co_customer.get_Customer("CODE", "CO-LOAD");
            }

            //=====
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ LINER/CARRIER/CO-LOADER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Liner_Carr_Co_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Liner_Carr_Co.Properties.PopupControl = pop_Help1;
        }

        private void pop_Liner_Carr_Co_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Liner_Carr_Co.Text == "")
            {
                txt_Liner_Carr_Co.Text = "";
                //pop_Agent.Focus();
                return;
            }

            //=====
            dt_1 = f_co_customer.get_Customer(pop_Liner_Carr_Co.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Liner_Carr_Co.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                //pop_Agent.Focus();
            }
            else
            {
                XtraMessageBox.Show("Carrier / Liner / Co-Loader Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Liner_Carr_Co.Text = "";
                txt_Liner_Carr_Co.Text = "";
                //pop_Carr.Focus();
            }
            dt_1.Dispose();
        }

        private void frmSales_Input_SOP_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(860, 650);
        }

        private void frmSales_Input_SOP_Load(object sender, EventArgs e)
        {
            string Container_Type = null, Container_Unit=null;
            string sBuying, sSelling;
            int iRowHandle, iPos;

            if (lab_Ship_Method.Text.Trim() == "OE" || lab_Ship_Method.Text.Trim() == "OI")
            {
                clear_Freight("S");

                //=====
                dr_1 = f_co_container_type.get_ContainerType("Y");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        Container_Type = dr_1["c_code"].ToString().Trim();
                        cbo_FRT_Unit.Properties.Items.Add(Container_Type);
                        rep_Unit.Items.Add(Container_Type);
                    }
                }
                dr_1.Close();
                cbo_FRT_Unit.Text = "20DV";

                dr_1 = f_om_unit.get_UNIT();
                if (dr_1.HasRows)
                {
                    //=====
                    while (dr_1.Read())
                    {
                        Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                        cbo_FRT_Unit.Properties.Items.Add(Container_Unit);
                        rep_Unit.Items.Add(Container_Unit);
                    }
                }
                dr_1.Close();
            }
            else if (lab_Ship_Method.Text.Trim() == "AE" || lab_Ship_Method.Text.Trim() == "AI")
            {
                clear_Freight("A");

                dr_1 = f_om_unit.get_UNIT();
                if (dr_1.HasRows)
                {
                    //=====
                    while (dr_1.Read())
                    {
                        Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                        cbo_FRT_Unit.Properties.Items.Add(Container_Unit);
                        rep_Unit.Items.Add(Container_Unit);
                    }
                }
                dr_1.Close();
            }

            //=====
            cbo_B_CURR.Properties.Items.Add("KRW");
            cbo_B_CURR.Properties.Items.Add("USD");
            cbo_B_CURR.Properties.Items.Add("EUR");
            cbo_B_CURR.Text = "KRW";

            cbo_S_CURR.Properties.Items.Add("KRW");
            cbo_S_CURR.Properties.Items.Add("USD");
            cbo_S_CURR.Properties.Items.Add("EUR");
            cbo_S_CURR.Text = "KRW";


            //=====
            dr_2 = f_om_sales_frt.get_Sales_frt(txt_Sales_No.Text.Trim());
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    grd_FRT_View.AddNewRow();
                    iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);

                    sBuying = dr_2["BUYING"].ToString().Trim();
                    if (sBuying != "")
                    {
                        iPos = sBuying.IndexOf("/");
                        if (iPos < 0)
                        {
                            if (char.IsDigit(sBuying, 0))
                                sBuying = string.Format("{0:#,##0.###}", double.Parse(sBuying));
                        }
                    }

                    sSelling = dr_2["SELLING"].ToString().Trim();
                    if (sSelling != "")
                    {
                        iPos = sSelling.IndexOf("/");
                        if (iPos < 0)
                        {
                            if (char.IsDigit(sSelling, 0))
                                sSelling = string.Format("{0:#,##0.###}", double.Parse(sSelling));
                        }
                    }

                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[0], dr_2["FRT_NAME"].ToString().Trim());
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[1], dr_2["FRT_CODE"].ToString().Trim());
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[2], dr_2["B_CURRENCY"].ToString().Trim());
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[3], sBuying);
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[4], dr_2["S_CURRENCY"].ToString().Trim());
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[5], sSelling);
                    grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[6], dr_2["UNIT"].ToString().Trim());

                }
            }
            dr_2.Close();
            grd_FRT_View.RefreshData();
            Application.DoEvents();
        }

        private void txt_M_Cnee_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != 13)
            {
                pop_M_Cnee.Text = "";
            }
        }

        private void numeral_Check(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void cmd_Copy_Insert_Click(object sender, EventArgs e)
        {
            int sFlag = 0;

            for (int j = 0; j < lst_Sales_No.ItemCount; j++)
            {
                if (cbo_Sop_List.Text.Trim() == lst_Sales_No.Items[j].ToString().Trim())
                {
                    sFlag = 1;
                }
            }

            if (sFlag == 0)
            {
                lst_Sales_No.Items.Add(cbo_Sop_List.Text.Trim());
            }
        }

        private void cmd_Copy_Delete_Click(object sender, EventArgs e)
        {
            lst_Sales_No.Items.Remove(lst_Sales_No.SelectedItem);
        }

        private void cmd_All_Copy_Insert_Click(object sender, EventArgs e)
        {
            int sFlag=0;

            for(int i=0;i<cbo_Sop_List.Properties.Items.Count;i++)
            {
                sFlag=0;

                for(int j=0;j<lst_Sales_No.ItemCount;j++)
                {
                    if (cbo_Sop_List.Properties.Items[i].ToString().Trim() == lst_Sales_No.Items[j].ToString().Trim())
                    {
                        sFlag = 1;
                    }
                }

                if (sFlag == 0)
                {
                    lst_Sales_No.Items.Add(cbo_Sop_List.Properties.Items[i].ToString().Trim());
                }
            }
        }

        private void cmd_All_Copy_Delete_Click(object sender, EventArgs e)
        {
            lst_Sales_No.Items.Clear();
        }

        private void txt_Ship_Type_EditValueChanged(object sender, EventArgs e)
        {

        }

        private void cbo_FRT_Name_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //=====
            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI") dr_1 = f_om_basic_freight.get_Basic_Freight("S", cbo_FRT_Name.Text);
            if (lab_Ship_Method.Text == "AE" || lab_Ship_Method.Text == "AI") dr_1 = f_om_basic_freight.get_Basic_Freight("A", cbo_FRT_Name.Text);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FRT_Code.Text = dr_1["FRT_CODE"].ToString();
                cbo_B_CURR.Focus();
            }
            dr_1.Close();
        }

        private void cmd_FR_Insert_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            if (cbo_FRT_Name.Text == "")
            {
                XtraMessageBox.Show("Freight Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                cbo_FRT_Name.Focus();
                return;
            }

            if (txt_Buying.Text.Trim() == "" && txt_Selling.Text.Trim() == "")
            {
                XtraMessageBox.Show("Buying Charge or Selling Charge.... not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Buying.Focus();
                return;
            }
            grd_FRT_View.RefreshData();
            //=====
            grd_FRT_View.AddNewRow();
            iRowHandle = grd_FRT_View.GetRowHandle(grd_FRT_View.DataRowCount);
            if (grd_FRT_View.IsNewItemRow(iRowHandle))
            {
                //=====
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[0], cbo_FRT_Name.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[1], txt_FRT_Code.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[2], cbo_B_CURR.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[3], txt_Buying.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[4], cbo_S_CURR.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[5], txt_Selling.Text.Trim());
                grd_FRT_View.SetRowCellValue(iRowHandle, grd_FRT_View.Columns[6], cbo_FRT_Unit.Text.Trim());
            }

            grd_FRT_View.RefreshData();
            Application.DoEvents();

            //=====
            cbo_FRT_Name.Focus();
        }

        private void cmd_FR_Delete_Click(object sender, EventArgs e)
        {
            //=====
            grd_FRT_View.DeleteRow(grd_FRT_View.FocusedRowHandle);
        }

        private void cbo_FRT_Name_TextChanged(object sender, EventArgs e)
        {
            //=====
            if (lab_Ship_Method.Text == "OE" || lab_Ship_Method.Text == "OI") dr_1 = f_om_basic_freight.get_Basic_Freight("S", cbo_FRT_Name.Text);
            if (lab_Ship_Method.Text == "AE" || lab_Ship_Method.Text == "AI") dr_1 = f_om_basic_freight.get_Basic_Freight("A", cbo_FRT_Name.Text);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_FRT_Code.Text = dr_1["FRT_CODE"].ToString();
                cbo_B_CURR.Focus();
            }
            dr_1.Close();

            //===== FRT Name 변경시 Buying 또는 Selling 값이 입력되어있으면 초기화
            txt_Buying.Text = "";
            txt_Selling.Text = "";
        }
    }
}