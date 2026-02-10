using System;
using System.Data;
using System.Windows.Forms;
using DevExpress.XtraEditors;

using System.Data.SqlClient;
using DevExpress.XtraGrid.Views.Grid;

using F_LOGIS_CODE.SQL;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.Report;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Columns;
using System.Globalization;
using System.Drawing;
using DevExpress.XtraGrid.Views.Grid.ViewInfo;
using DevExpress.XtraGrid;

namespace OMS.Form
{
    public partial class frmQuotation_Input : DevExpress.XtraEditors.XtraForm
    {
        

        //=====
        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();

        DataTable dt_Search_Main = new DataTable();
        DataTable dt_Search_Sub_Quotation = new DataTable();
        DataTable dt_Search_Sub_Cost = new DataTable();

        DataTable _tbl_Quotation = new DataTable();
        DataTable _tbl_Cost = new DataTable();

        SqlDataReader dr_1;

        string[] OrderFieldName = null;

        private DataTable Create_Quotation()
        {
            _tbl_Quotation.Columns.Add("seq", typeof(string));
            _tbl_Quotation.Columns.Add("frt_code", typeof(string));
            _tbl_Quotation.Columns.Add("frt_name", typeof(string));
            _tbl_Quotation.Columns.Add("flo", typeof(string));
            _tbl_Quotation.Columns.Add("gubun_pc", typeof(string));
            _tbl_Quotation.Columns.Add("curr", typeof(string));
            _tbl_Quotation.Columns.Add("rate", typeof(string));
            _tbl_Quotation.Columns.Add("exc_rate", typeof(string));
            _tbl_Quotation.Columns.Add("qty", typeof(string));
            _tbl_Quotation.Columns.Add("unit", typeof(string));
            _tbl_Quotation.Columns.Add("amount", typeof(string));
            _tbl_Quotation.Columns.Add("cust_id", typeof(string));
            _tbl_Quotation.Columns.Add("cust_name", typeof(string));
            _tbl_Quotation.Columns.Add("remark", typeof(string));

            return _tbl_Quotation;
        }

        private DataTable Create_Cost()
        {
            _tbl_Cost.Columns.Add("seq", typeof(string));
            _tbl_Cost.Columns.Add("frt_code", typeof(string));
            _tbl_Cost.Columns.Add("frt_name", typeof(string));
            _tbl_Cost.Columns.Add("flo", typeof(string));
            _tbl_Cost.Columns.Add("gubun_pc", typeof(string));
            _tbl_Cost.Columns.Add("curr", typeof(string));
            _tbl_Cost.Columns.Add("rate", typeof(string));
            _tbl_Cost.Columns.Add("exc_rate", typeof(string));
            _tbl_Cost.Columns.Add("qty", typeof(string));
            _tbl_Cost.Columns.Add("unit", typeof(string));
            _tbl_Cost.Columns.Add("amount", typeof(string));
            _tbl_Cost.Columns.Add("cust_id", typeof(string));
            _tbl_Cost.Columns.Add("cust_name", typeof(string));
            _tbl_Cost.Columns.Add("remark", typeof(string));

            return _tbl_Cost;
        }

        public frmQuotation_Input()
        {
            InitializeComponent();

            OrderFieldName = new string[14];

            //=====
            OrderFieldName[0] = "seq";
            OrderFieldName[1] = "frt_code";
            OrderFieldName[2] = "frt_name";
            OrderFieldName[3] = "flo";
            OrderFieldName[4] = "gubun_pc";
            OrderFieldName[5] = "curr";
            OrderFieldName[6] = "rate";
            OrderFieldName[7] = "qty";
            OrderFieldName[8] = "unit";
            OrderFieldName[9] = "amount";
            OrderFieldName[10] = "cust_id";
            OrderFieldName[11] = "cust_name";
            OrderFieldName[12] = "remark";
            OrderFieldName[13] = "exc_rate";

            //=====
            tab_Con_2.SelectedTabPage = tab_Quotation;

            //=====
            grd_Quotation.DataSource = Create_Quotation();
            grd_Cost.DataSource = Create_Cost();

            //=====
            dtm_Validate.Text = Common.convert_8_DateTime(DateTime.Today.ToString("yyyyMMdd"));

            //=====
            mem_Remark.Text = "- 상기의 비용 중 `*` 표시 항목은 부가세 별도 입니다. \r\n" +
                              "- 상기 운임과 스케쥴은 선사의 사정에 의하여 변경 될 수 있습니다. \r\n" +
                              "- 별도 검사나 추가 작업 필요 시 추가 비용 발생 가능 합니다.";
        }

        private void pop_Cust_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer("CODE", "CUSTOMER");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Fr_Frt_Code_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            switch ( cbo_Ship_Method.Text.Trim() )
            {
                case "Ocean Export": dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight_SHIP_Flag("'S', 'C'", "'O' , 'C'", "ALL"); break;
                case "Ocean Import": dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight_SHIP_Flag("'S', 'C'", "'I' , 'C'", "ALL"); break;
                case "Air Export": dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight_SHIP_Flag("'A', 'C'", "'O' , 'C'", "ALL"); break;
                case "Air Import": dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight_SHIP_Flag("'A', 'C'", "'I' , 'C'", "ALL"); break;
                default: dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight_DT(); break;
            }
            
            grd_Help1_View.Columns[0].FieldName = "frt_code";
            grd_Help1_View.Columns[1].FieldName = "frt_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ FREIGHT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            dt_1.Dispose();
        }

        private void pop_Fr_Cust_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_1 = f_co_customer.get_Customer_Multi("'C', 'P'");
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER / PARTNER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            dt_1.Dispose();
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Fr_Frt_Code_Enter(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text.Trim() == "")
            {
                cbo_Ship_Method.Focus();
                return;
            }

            pop_Fr_Frt_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_Fr_Cust_ID_Enter(object sender, EventArgs e)
        {
            pop_Fr_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();

                pop_Fr_Cust_ID.Text = pop_Cust_ID.Text.Trim();
                txt_Fr_Cust_Name.Text = txt_Cust_Name.Text.Trim();

                dt_1.Clear();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_Cust_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void pop_Fr_Frt_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Fr_Frt_Code.Text == "")
            {
                txt_Fr_Frt_Name.Text = "";
                return;
            }

            //=====
            dt_1 = F_LOGIS_CODE.SQL.f_co_freight.get_Freight(pop_Fr_Frt_Code.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                txt_Fr_Frt_Name.Text = dt_1.Rows[0]["FRT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Freight Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Fr_Frt_Code.Text = "";
                txt_Fr_Frt_Name.Text = "";
            }

            dt_1.Dispose();
        }

        private void pop_Fr_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Fr_Cust_ID.Text == "")
            {
                txt_Fr_Cust_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_Fr_Cust_ID.Text.Trim());
            if (dt_1.Rows.Count > 0)
            {
                if (dt_1.Rows[0]["CUST_KNAME"].ToString().Trim() != "")
                {
                    txt_Fr_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
                }
                else
                {
                    txt_Fr_Cust_Name.Text = dt_1.Rows[0]["CUST_ENAME"].ToString();
                }

                dt_1.Clear();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Fr_Cust_ID.Text = "";
            }
            dt_1.Dispose();
        }

        private void Form_Clear()
        {
            //=====
            txt_Sales_No.Text = "";
            cbo_Curr.Text = "";
            txt_Exc_Rate.Text = "";
            txt_Quotation_No.Text = "";
            dtm_Validate.Text = "";
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            pop_PIC_ID.Text = "";
            txt_PIC_Name.Text = "";
            pop_POL.Text = "";
            txt_POL.Text = "";
            pop_POD.Text = "";
            txt_POD.Text = "";
            txt_Subject.Text = "";
            cbo_Ship_Method.Text = "";
            cbo_Cargo_Type.Text = "";
            cbo_Terms.Text = "";
            cbo_Sales_Type.Text = "";
            mem_Remark.Text = "";

            //=====
            GridClear();
        }

        public void GridClear()
        {
            //=====
            _tbl_Quotation.Clear();
            grd_Quotation.DataSource = null;
            grd_Quotation.DataSource = _tbl_Quotation;

            _tbl_Cost.Clear();
            grd_Cost.DataSource = null;
            grd_Cost.DataSource = _tbl_Cost;
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sQuotation_No = "";
            string sShip_Method = "", sSales_Type = "", sCargo_Type = "";

            //=====
            sQuotation_No = txt_Quotation_No.Text.Trim();

            Form_Clear(); Application.DoEvents();

            txt_Quotation_No.Text = sQuotation_No.Trim();

            //=====
            dt_Search_Main = f_sl_quo_main.get_Quo_Main(txt_Quotation_No.Text.Trim());

            if (dt_Search_Main.Rows.Count > 0)
            {
                txt_Sales_No.Text = dt_Search_Main.Rows[0]["sales_no"].ToString().Trim();

                dtm_Validate.Text = Common.convert_8_DateTime(dt_Search_Main.Rows[0]["validate"].ToString().Trim());

                txt_WriteBy.Text = dt_Search_Main.Rows[0]["w_id"].ToString().Trim();
                txt_w_dt.Text = Common.convert_8_DateTime(dt_Search_Main.Rows[0]["w_dt"].ToString().Trim());

                pop_Cust_ID.Text = dt_Search_Main.Rows[0]["cust_id"].ToString().Trim();
                txt_Cust_Name.Text = dt_Search_Main.Rows[0]["cust_name"].ToString().Trim();

                pop_Fr_Cust_ID.Text = pop_Cust_ID.Text.Trim();
                txt_Fr_Cust_Name.Text = txt_Cust_Name.Text.Trim();

                pop_PIC_ID.Text = dt_Search_Main.Rows[0]["cust_pic_id"].ToString().Trim();
                txt_PIC_Name.Text = dt_Search_Main.Rows[0]["cust_pic_name"].ToString().Trim();

                pop_POL.Text = dt_Search_Main.Rows[0]["pol_code"].ToString().Trim();
                txt_POL.Text = dt_Search_Main.Rows[0]["pol_name"].ToString().Trim();

                pop_POD.Text = dt_Search_Main.Rows[0]["pod_code"].ToString().Trim();
                txt_POD.Text = dt_Search_Main.Rows[0]["pod_name"].ToString().Trim();

                txt_Subject.Text = dt_Search_Main.Rows[0]["subject"].ToString().Trim();

                // Ship Method ( OE : Ocean Export , OI : Ocean Import , AE : Air Export , AI : Air Import , TT : Triangle , NN : NONE
                sShip_Method = dt_Search_Main.Rows[0]["ship_method"].ToString().Trim();

                switch (sShip_Method.Trim())
                {
                    case "OE": cbo_Ship_Method.Text = "Ocean Export"; break;
                    case "OI": cbo_Ship_Method.Text = "Ocean Import"; break;
                    case "AE": cbo_Ship_Method.Text = "Air Export"; break;
                    case "AI": cbo_Ship_Method.Text = "Air Import"; break;
                    case "TT": cbo_Ship_Method.Text = "Triangle"; break;
                    case "NN": cbo_Ship_Method.Text = "NONE"; break;
                }

                cbo_Terms.Text = dt_Search_Main.Rows[0]["terms"].ToString().Trim();

                // Sales Type ( S : SALES , O : NOMI , F : FREE , L : LEAD , N : NONE )
                sSales_Type = dt_Search_Main.Rows[0]["sales_type"].ToString().Trim();

                switch (sSales_Type.Trim())
                {
                    case "S": cbo_Sales_Type.Text = "SALES"; break;
                    case "O": cbo_Sales_Type.Text = "NOMI"; break;
                    case "F": cbo_Sales_Type.Text = "FREE"; break;
                    case "L": cbo_Sales_Type.Text = "LEAD"; break;
                    case "N": cbo_Sales_Type.Text = "NONE"; break;
                }

                // Cargo Type ( F : FCL , L : LCL )
                sCargo_Type = dt_Search_Main.Rows[0]["cargo_type"].ToString().Trim();

                switch (sCargo_Type.Trim())
                {
                    case "F": cbo_Cargo_Type.Text = "FCL"; break;
                    case "L": cbo_Cargo_Type.Text = "LCL"; break;
                }

                // Currency , Exchange Rate
                cbo_Curr.Text = dt_Search_Main.Rows[0]["curr"].ToString().Trim();
                txt_Exc_Rate.Text = dt_Search_Main.Rows[0]["exc_rate"].ToString().Trim();

                // Remark
                mem_Remark.Text = dt_Search_Main.Rows[0]["remark"].ToString().Trim();

                //===== Quotation Sub Quotation Grid
                dt_Search_Sub_Quotation = f_sl_quo_sub.get_Quo_Sub(txt_Quotation_No.Text.Trim(), "Q");

                for (int i = 0; i < dt_Search_Sub_Quotation.Rows.Count; i++)
                {
                    grd_Quotation_View.AddNewRow();
                    iRowHandle = grd_Quotation_View.GetRowHandle(grd_Quotation_View.DataRowCount);

                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["seq"], dt_Search_Sub_Quotation.Rows[i]["seq"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["frt_code"], dt_Search_Sub_Quotation.Rows[i]["frt_code"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["frt_name"], dt_Search_Sub_Quotation.Rows[i]["frt_name"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["flo"], dt_Search_Sub_Quotation.Rows[i]["gubun_flo"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["gubun_pc"], dt_Search_Sub_Quotation.Rows[i]["gubun_pc"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["curr"], dt_Search_Sub_Quotation.Rows[i]["curr"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["rate"], dt_Search_Sub_Quotation.Rows[i]["rate"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["exc_rate"], dt_Search_Sub_Quotation.Rows[i]["exc_rate"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["qty"], dt_Search_Sub_Quotation.Rows[i]["qty"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["unit"], dt_Search_Sub_Quotation.Rows[i]["unit"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["amount"], dt_Search_Sub_Quotation.Rows[i]["amount"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["cust_id"], dt_Search_Sub_Quotation.Rows[i]["cust_id"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["cust_name"], dt_Search_Sub_Quotation.Rows[i]["cust_name"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, grd_Quotation_View.Columns["remark"], dt_Search_Sub_Quotation.Rows[i]["remark"].ToString().Trim());
                }

                //===== Quotation Sub Cost Grid
                dt_Search_Sub_Cost = f_sl_quo_sub.get_Quo_Sub(txt_Quotation_No.Text.Trim(), "C");

                for (int i = 0; i < dt_Search_Sub_Cost.Rows.Count; i++)
                {
                    grd_Cost_View.AddNewRow();
                    iRowHandle = grd_Cost_View.GetRowHandle(grd_Cost_View.DataRowCount);

                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["seq"], dt_Search_Sub_Cost.Rows[i]["seq"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["frt_code"], dt_Search_Sub_Cost.Rows[i]["frt_code"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["frt_name"], dt_Search_Sub_Cost.Rows[i]["frt_name"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["flo"], dt_Search_Sub_Cost.Rows[i]["gubun_flo"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["gubun_pc"], dt_Search_Sub_Cost.Rows[i]["gubun_pc"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["curr"], dt_Search_Sub_Cost.Rows[i]["curr"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["rate"], dt_Search_Sub_Cost.Rows[i]["rate"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["exc_rate"], dt_Search_Sub_Cost.Rows[i]["exc_rate"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["qty"], dt_Search_Sub_Cost.Rows[i]["qty"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["unit"], dt_Search_Sub_Cost.Rows[i]["unit"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["amount"], dt_Search_Sub_Cost.Rows[i]["amount"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["cust_id"], dt_Search_Sub_Cost.Rows[i]["cust_id"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["cust_name"], dt_Search_Sub_Cost.Rows[i]["cust_name"].ToString().Trim());
                    grd_Cost_View.SetRowCellValue(iRowHandle, grd_Cost_View.Columns["remark"], dt_Search_Sub_Cost.Rows[i]["remark"].ToString().Trim());
                }

                //=====
                grd_Quotation_View.RefreshData();
                grd_Cost_View.RefreshData();


                if (grd_Quotation_View.DataRowCount > 0) grd_Quotation_View.MoveFirst();
                if (grd_Cost_View.DataRowCount > 0) grd_Cost_View.MoveFirst();
            }
            else
            {
                XtraMessageBox.Show("Quotation Data not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sQuotation_No = "";
            string sCheck_Data = "";
            bool bCheck_Data = false;

            //=====
            if (txt_Sales_No.Text.Trim() != "")
            {
                sCheck_Data = f_om_sales_detail.check_Sales_Detail_Quotation(txt_Sales_No.Text.Trim(), "", "BLANK");

                if (sCheck_Data == "Y")
                {
                    if (txt_Quotation_No.Text.Trim() != "")
                    {
                        bCheck_Data = f_sl_quo_main.check_Quo_Main(txt_Quotation_No.Text.Trim());
                    }
                    else
                    {
                        bCheck_Data = false;
                    }

                    if (bCheck_Data == false)
                    {
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel") return;

                        //===== Get Quotation No ( 자동 채번 )
                        sQuotation_No = F_LOGIS_CODE.SQL.f_co_set_no.getSetNo("QUOTATION");

                        sResult = f_sl_quo_main.save_Quo_Main(this, sQuotation_No);

                        //===== Sales Management Quotation Update
                        sResult = f_om_sales_detail.update_Sales_Detail_Quotation(txt_Sales_No.Text.Trim(), sQuotation_No.Trim(), "Y", Common.comVarUserDate);

                        save_Quo_Cost(sQuotation_No.Trim());

                        txt_Quotation_No.Text = sQuotation_No;
                    }
                    else
                    {
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to update it...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel") return;

                        //===== Sales Management Quotation Update
                        sResult = f_om_sales_detail.update_Sales_Detail_Quotation(txt_Sales_No.Text.Trim(), txt_Quotation_No.Text.Trim(), "Y", Common.comVarUserDate);

                        sResult = f_sl_quo_main.update_Quo_Main(this);

                        save_Quo_Cost(txt_Quotation_No.Text.Trim());
                    }
                }
                else
                {
                    if (txt_Quotation_No.Text.Trim() == "") return;

                    sCheck_Data = f_om_sales_detail.check_Sales_Detail_Quotation(txt_Sales_No.Text.Trim(), txt_Quotation_No.Text.Trim(), "EXIST");

                    if (sCheck_Data == "Y")
                    {
                        DialogResult sYesNo = XtraMessageBox.Show("Would you like to update it...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel") return;

                        sResult = f_sl_quo_main.update_Quo_Main(this);

                        save_Quo_Cost(txt_Quotation_No.Text.Trim());
                    }
                    else
                    {
                        XtraMessageBox.Show("Already Created Quotation Number...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        return;
                    }
                }
            }
            else
            {
                bCheck_Data = f_sl_quo_main.check_Quo_Main(txt_Quotation_No.Text.Trim());

                if (bCheck_Data == false)
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel") return;

                    //===== Get Quotation No ( 자동 채번 )
                    sQuotation_No = F_LOGIS_CODE.SQL.f_co_set_no.getSetNo("QUOTATION");

                    sResult = f_sl_quo_main.save_Quo_Main(this, sQuotation_No);

                    save_Quo_Cost(sQuotation_No.Trim());

                    txt_Quotation_No.Text = sQuotation_No;
                }
                else
                {
                    DialogResult sYesNo = XtraMessageBox.Show("Would you like to update it...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel") return;

                    sResult = f_sl_quo_main.update_Quo_Main(this);

                    save_Quo_Cost(txt_Quotation_No.Text.Trim());
                }
            }
            


        

            //=====
            cmd_Search_Click(null, null); Application.DoEvents();

        }

        private void save_Quo_Cost(string sArg_Quotation_No)
        {
            //=====
            GridView[] Arr_Grid_View = { grd_Quotation_View, grd_Cost_View };
            string[] sArr_Q_C = { "Q", "C" };

            //=====
            string sSEQ = "";
            string sFrt_Code = "";
            string sFrt_Name = "";
            string sFLO = "";
            string sGubun_PC = "";
            string sCurr = "";
            string sRate = "";
            string sExc_Rate = "";
            string sQty = "";
            string sUnit = "";
            string sAmount = "";
            string sCust_ID = "";
            string sCust_Name = "";
            string sRemark = "";
            string sResult = "";

            //=====
            sResult = f_sl_quo_sub.delete_Quo_Sub(sArg_Quotation_No);

            //=====
            for (int j = 0; j < 2; j++)
            {
                //=====
                for (int i = 0; i <= Arr_Grid_View[j].DataRowCount - 1; i++)
                {
                    sSEQ = (i + 1).ToString("00");

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["frt_code"]).ToString().Trim() != "")
                        sFrt_Code = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["frt_code"]).ToString().Trim();
                    else
                        sFrt_Code = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["frt_name"]).ToString().Trim() != "")
                        sFrt_Name = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["frt_name"]).ToString().Trim();
                    else
                        sFrt_Name = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["flo"]).ToString().Trim() != "")
                        sFLO = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["flo"]).ToString().Trim();
                    else
                        sFLO = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["gubun_pc"]).ToString().Trim() != "")
                        sGubun_PC = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["gubun_pc"]).ToString().Trim();
                    else
                        sGubun_PC = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["curr"]).ToString().Trim() != "")
                        sCurr = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["curr"]).ToString().Trim();
                    else
                        sCurr = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["rate"]).ToString().Trim() != "")
                        sRate = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["rate"]).ToString().Trim();
                    else
                        sRate = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["exc_rate"]).ToString().Trim() != "")
                        sExc_Rate = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["exc_rate"]).ToString().Trim();
                    else
                        sExc_Rate = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["qty"]).ToString().Trim() != "")
                        sQty = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["qty"]).ToString().Trim();
                    else
                        sQty = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["unit"]).ToString().Trim() != "")
                        sUnit = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["unit"]).ToString().Trim();
                    else
                        sUnit = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["amount"]).ToString().Trim() != "")
                        sAmount = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["amount"]).ToString().Trim();
                    else
                        sAmount = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["cust_id"]).ToString().Trim() != "")
                        sCust_ID = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["cust_id"]).ToString().Trim();
                    else
                        sCust_ID = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["cust_name"]).ToString().Trim() != "")
                        sCust_Name = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["cust_name"]).ToString().Trim();
                    else
                        sCust_Name = "";

                    if (Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["remark"]).ToString().Trim() != "")
                        sRemark = Arr_Grid_View[j].GetRowCellValue(i, Arr_Grid_View[j].Columns["remark"]).ToString().Trim();
                    else
                        sRemark = "";

                    //=====
                    sResult = f_sl_quo_sub.save_Quo_Sub(sArg_Quotation_No, sArr_Q_C[j].Trim(), sSEQ.Trim(), sFrt_Code.Trim(), sFrt_Name.Trim(),
                                                        sFLO.Trim(), sGubun_PC.Trim(), sCurr.Trim(), sRate.Trim(), sExc_Rate.Trim(), sQty.Trim(), sUnit.Trim(), sAmount.Trim(), sCust_ID.Trim(),
                                                        sCust_Name.Trim(), sRemark.Trim());

                }
            }


        }

      
        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_Quotation_No.Text.Trim() == "") return;
            if (grd_Quotation_View.DataRowCount == 0) return;

            //===== Quotation Print
            Quotation_Print qp = new Quotation_Print();
            ReportPrintTool rt = new ReportPrintTool(qp);

            DataTable dt_F = new DataTable();
            DataTable dt_L = new DataTable();
            DataTable dt_O = new DataTable();

            double dAmount = 0.00;

            //=====
            int iF_Count = 0;
            int iL_Count = 0;
            int iO_Count = 0;

            qp.PaperKind = System.Drawing.Printing.PaperKind.A4;

            qp.xr_Receiver.Text = txt_Cust_Name.Text.Trim() + " " + txt_PIC_Name.Text.Trim();
            qp.xr_Subject.Text = txt_Subject.Text.Trim();
            qp.xr_Sender.Text = "포맨해운항공" + " " + Common.comVarUser_K_Name;

            qp.xr_Validate.Text = dtm_Validate.Text.Trim();

            qp.xr_Quotation_No.Text = txt_Quotation_No.Text.Trim();

            switch ( cbo_Ship_Method.Text.Trim() )
            {
                case "Ocean Export": qp.xr_Ship_Text.Text = "해상"; break;
                case "Ocean Import": qp.xr_Ship_Text.Text = "해상"; break;
                case "Air Export": qp.xr_Ship_Text.Text = "항공"; break;
                case "Air Import": qp.xr_Ship_Text.Text = "항공"; break;
            }

            qp.xr_Cargo_Type.Text = cbo_Cargo_Type.Text.Trim();
            qp.xr_Terms.Text = cbo_Terms.Text.Trim();

            qp.xr_POL.Text = txt_POL.Text.Trim();
            qp.xr_POD.Text = txt_POD.Text.Trim();

            qp.xr_Today.Text = DateTime.Now.ToString("yyyy년 MM월 dd일");

            qp.xr_Currency.Text = cbo_Curr.Text.Trim();

            if (txt_Exc_Rate.Text.Trim() == "") txt_Exc_Rate.Text = "0";

            qp.xr_Exchange_Rate.Text = string.Format("{0:#,#0.00}", double.Parse(txt_Exc_Rate.Text.Trim()));

            qp.xr_Remark.Text = mem_Remark.Text.Trim();

            qp.xr_Sig.Text = Common.comVarUser_K_Name + " 드림.";

            qp.xr_TEL.Text = Common.comVarUser_TEL;
            qp.xr_MOBILE.Text = Common.comVarUser_Mobile;

            //=====
            foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
            {
                dt_F.Columns.Add(column.FieldName, column.ColumnType);
                dt_L.Columns.Add(column.FieldName, column.ColumnType);
                dt_O.Columns.Add(column.FieldName, column.ColumnType);
            }

            for (int i = 0; i < grd_Quotation_View.DataRowCount; i++)
            {
                // Ocean Export OR Air Export
                if (cbo_Ship_Method.Text.Trim() == "Ocean Export" || cbo_Ship_Method.Text.Trim() == "Air Export" || cbo_Ship_Method.Text.Trim() == "NONE")
                {
                    if (grd_Quotation_View.GetRowCellValue(i, "gubun_pc").ToString().Trim() == "P")
                    {
                        if (grd_Quotation_View.GetRowCellValue(i, "amount").ToString().Trim() != "")
                        {
                            dAmount += double.Parse(grd_Quotation_View.GetRowCellValue(i, "amount").ToString().Trim());
                        }

                        switch (grd_Quotation_View.GetRowCellValue(i, "flo").ToString().Trim())
                        {
                            case "F":
                                DataRow row_F = dt_F.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_F[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_F.Rows.Add(row_F);

                                iF_Count = iF_Count + 1;
                                break;

                            case "L":
                                DataRow row_L = dt_L.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_L[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_L.Rows.Add(row_L);

                                iL_Count = iL_Count + 1;
                                break;

                            case "O":
                                DataRow row_O = dt_O.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_O[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_O.Rows.Add(row_O);

                                iO_Count = iO_Count + 1;
                                break;
                            default:

                                break;

                        }
                    }
                }

                // Ocean Import OR Air Import
                if (cbo_Ship_Method.Text.Trim() == "Ocean Import" || cbo_Ship_Method.Text.Trim() == "Air Import" || cbo_Ship_Method.Text.Trim() == "NONE")
                {
                    if (grd_Quotation_View.GetRowCellValue(i, "gubun_pc").ToString().Trim() == "C")
                    {
                        if (grd_Quotation_View.GetRowCellValue(i, "amount").ToString().Trim() != "")
                        {
                            dAmount += double.Parse(grd_Quotation_View.GetRowCellValue(i, "amount").ToString().Trim());
                        }

                        switch (grd_Quotation_View.GetRowCellValue(i, "flo").ToString().Trim())
                        {
                            case "F":
                                DataRow row_F = dt_F.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_F[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_F.Rows.Add(row_F);

                                iF_Count = iF_Count + 1;
                                break;

                            case "L":
                                DataRow row_L = dt_L.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_L[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_L.Rows.Add(row_L);

                                iL_Count = iL_Count + 1;
                                break;

                            case "O":
                                DataRow row_O = dt_O.NewRow();

                                foreach (GridColumn column in grd_Quotation_View.VisibleColumns)
                                {
                                    row_O[column.FieldName] = grd_Quotation_View.GetRowCellValue(i, column);
                                }
                                dt_O.Rows.Add(row_O);

                                iO_Count = iO_Count + 1;
                                break;
                            default:

                                break;

                        }
                    }
                }
              
            }

            //=====
            grd_F.DataSource = dt_F;
            grd_F_View.RefreshData();

            grd_L.DataSource = dt_L;
            grd_L_View.RefreshData();

            grd_O.DataSource = dt_O;
            grd_O_View.RefreshData();

            if (rad_Type_1.Checked == true)
            {
                qp.xr_Amt_Total.Text = "₩ " + string.Format("{0:#,###}", dAmount);

                if (cbo_Ship_Method.Text == "Air Export" || cbo_Ship_Method.Text == "Air Import")
                {
                    grd_F_View.Columns["qty"].Caption = "KG";
                    grd_F_View.Columns["unit"].Visible = false;
                    
                    grd_L_View.Columns["qty"].Visible = false;
                    grd_L_View.Columns["unit"].Visible = true;
                    
                    grd_O_View.Columns["qty"].Visible = false;
                    grd_O_View.Columns["unit"].Visible = true;

                    grd_F_View.Columns["amount"].Visible = false;
                    grd_L_View.Columns["amount"].Visible = true;
                    grd_O_View.Columns["amount"].Visible = true;

                    qp.xr_lbl_CargoType.Visible = false;
                    qp.xr_lbl_CargoType_semi.Visible = false;

                    qp.xr_lbl_POL.Text = "- Departure Port";
                    qp.xr_lbl_POD.Text = "- Arrival Port";
                }
                else
                {
                    grd_F_View.Columns["qty"].Caption = "QTY";
                    grd_F_View.Columns["qty"].Visible = true;
                    grd_F_View.Columns["unit"].Visible = true;
                    
                    grd_L_View.Columns["qty"].Visible = true;
                    grd_O_View.Columns["qty"].Visible = true;

                    grd_F_View.Columns["amount"].Visible = true;
                    grd_L_View.Columns["amount"].Visible = true;
                    grd_O_View.Columns["amount"].Visible = true;

                    qp.xr_lbl_CargoType.Visible = true;
                    qp.xr_lbl_CargoType_semi.Visible = true;

                    qp.xr_lbl_POL.Text = "- Port Of Loading";
                    qp.xr_lbl_POD.Text = "- Port Of Discharge";
                }
            }
            else
            {
                if (cbo_Ship_Method.Text == "Air Export" || cbo_Ship_Method.Text == "Air Import")
                {
                    grd_F_View.Columns["qty"].Caption = "KG";
                    grd_F_View.Columns["unit"].Visible = false;

                    grd_L_View.Columns["qty"].Visible = false;
                    grd_L_View.Columns["unit"].Visible = true;

                    grd_O_View.Columns["qty"].Visible = false;
                    grd_O_View.Columns["unit"].Visible = true;

                    grd_F_View.Columns["amount"].Visible = false;
                    grd_L_View.Columns["amount"].Visible = false;
                    grd_O_View.Columns["amount"].Visible = false;

                    qp.xr_lbl_CargoType.Visible = false;
                    qp.xr_lbl_CargoType_semi.Visible = false;

                    qp.xr_lbl_POL.Text = "- Departure Port";
                    qp.xr_lbl_POD.Text = "- Arrival Port";
                }
                else
                {
                    grd_F_View.Columns["qty"].Caption = "QTY";
                    grd_F_View.Columns["qty"].Visible = false;
                    grd_F_View.Columns["unit"].Visible = true;
                    grd_F_View.Columns["amount"].Visible = false;
                    
                    grd_L_View.Columns["amount"].Visible = false;
                    grd_L_View.Columns["qty"].Visible = false;

                    grd_O_View.Columns["amount"].Visible = false;
                    grd_O_View.Columns["qty"].Visible = false;

                    qp.xr_lbl_CargoType.Visible = true;
                    qp.xr_lbl_CargoType_semi.Visible = true;

                    qp.xr_lbl_POL.Text = "- Port Of Loading";
                    qp.xr_lbl_POD.Text = "- Port Of Discharge";
                }

                qp.xr_lbl_Total.Visible = false;
                qp.xr_Amt_Total.Visible = false;
            }

            if (grd_F_View.DataRowCount > 0)
            {
                qp.printable_F.PrintableComponent = grd_F;
                qp.xr_lbl_Freight_Charge.Visible = true;
            }
            
            if (grd_L_View.DataRowCount > 0)
            {
                qp.printable_L.PrintableComponent = grd_L;
                qp.xr_lbl_Local_Charge.Visible = true;
            }
            
            if (grd_O_View.DataRowCount > 0)
            {
                qp.printable_O.PrintableComponent = grd_O;
                qp.xr_lbl_Oversea_Charge.Visible = true;
            }

            //=====
            if (iF_Count == 0 && iL_Count > 0 && iO_Count == 0)
            {
                qp.printable_L.LocationF = new PointF(0, 33);
                qp.xr_lbl_Local_Charge.LocationF = new PointF(0, 10);
            }
            else if (iF_Count == 0 && iL_Count == 0 && iO_Count > 0)
            {
                qp.printable_O.LocationF = new PointF(0, 33);
                qp.xr_lbl_Oversea_Charge.LocationF = new PointF(0, 10);
            }
            else if (iF_Count == 0 && iL_Count > 0 && iO_Count > 0)
            {
                qp.printable_L.LocationF = new PointF(0, 33);
                qp.printable_O.LocationF = new PointF(0, 99);

                qp.xr_lbl_Local_Charge.LocationF = new PointF(0, 10);
                qp.xr_lbl_Oversea_Charge.LocationF = new PointF(0, 76);
            }
            else if (iF_Count > 0 && iL_Count == 0 && iO_Count > 0)
            {
                qp.printable_O.LocationF = new PointF(0, 99);

                qp.xr_lbl_Oversea_Charge.LocationF = new PointF(0, 76);
            }

            rt.ShowPreview();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";

            if (txt_Quotation_No.Text.Trim() == "") return;

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel") return;

            //===== Sales Management Quotation Update
            sResult = f_om_sales_detail.update_Sales_Detail_Quotation(txt_Sales_No.Text.Trim(), "", "", "");

            sResult = f_sl_quo_main.delete_Quo_Main(txt_Quotation_No.Text.Trim());

            sResult = f_sl_quo_sub.delete_Quo_Sub(txt_Quotation_No.Text.Trim());

            Form_Clear();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Fr_Insert_Click(object sender, EventArgs e)
        {
            if (pop_Fr_Frt_Code.Text.Trim() == "")
            {
                pop_Fr_Frt_Code.Focus();
                return;
            }

            //=====
            int iRowHandle;
            int grid_Seq = 0;
            int maxVal = 0;
            string sMaxVal = "";
            GridView[] grid_Array = { grd_Quotation_View, grd_Cost_View };

            Cursor.Current = Cursors.WaitCursor;

            switch (tab_Con_2.SelectedTabPageIndex)
            {
                case 0: grid_Seq = 0; break;
                case 1: grid_Seq = 1; break;
            }

            for (int i = 0; i < grid_Array[grid_Seq].DataRowCount; i++)
            {
                iRowHandle = grid_Array[grid_Seq].GetRowHandle(i);

                if (int.Parse(grid_Array[grid_Seq].GetRowCellValue(iRowHandle, "seq").ToString().Trim()) > maxVal)
                {
                    maxVal = int.Parse(grid_Array[grid_Seq].GetRowCellValue(iRowHandle, "seq").ToString().Trim());
                }
            }

            sMaxVal = (maxVal + 1).ToString("00");

            grid_Array[grid_Seq].AddNewRow();

            iRowHandle = grid_Array[grid_Seq].GetRowHandle(grid_Array[grid_Seq].DataRowCount);

            if (grid_Array[grid_Seq].IsNewItemRow(iRowHandle))
            {
                //=====
                // seq
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["seq"], sMaxVal);

                // frt_code
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["frt_code"], pop_Fr_Frt_Code.Text.Trim());

                // frt_name
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["frt_name"], txt_Fr_Frt_Name.Text.Trim());

                // F/L/O
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["flo"], cbo_Fr_Type.Text.Trim());

                // gubun_pc
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["gubun_pc"], cbo_Fr_Gubun_PC.Text.Trim());

                // curr
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["curr"], cbo_Fr_Curr.Text.Trim());

                // Rate
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["rate"], txt_Fr_Rate.Text.Trim());

                // exc_rate
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["exc_rate"], txt_Fr_Exc_Rate.Text.Trim());

                // qty
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["qty"], txt_Fr_Package.Text.Trim());

                // unit
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["unit"], cbo_Fr_Unit.Text.Trim());

                // amount
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["amount"], txt_Fr_Amount.Text.Trim());

                // cust_id
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["cust_id"], pop_Fr_Cust_ID.Text.Trim());

                // cust_name
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["cust_name"], txt_Fr_Cust_Name.Text.Trim());

                // remark
                grid_Array[grid_Seq].SetRowCellValue(iRowHandle, grid_Array[grid_Seq].Columns["remark"], txt_Fr_Remark.Text.Trim());
            }

            grid_Array[grid_Seq].RefreshData();

            //=====
            pop_Fr_Frt_Code.Text = "";
            txt_Fr_Frt_Name.Text = "";
            cbo_Fr_Type.Text = "";
            cbo_Fr_Gubun_PC.Text = "";
            cbo_Fr_Curr.Text = "";
            txt_Fr_Rate.Text = "";
            txt_Fr_Exc_Rate.Text = "";
            txt_Fr_Package.Text = "";
            cbo_Fr_Unit.Text = "";
            txt_Fr_Amount.Text = "";
            //pop_Fr_Cust_ID.Text = "";
            //txt_Fr_Cust_Name.Text = "";
            txt_Fr_Remark.Text = "";

            pop_Fr_Frt_Code.Focus();

            Cursor.Current = Cursors.Default;
        }

        private void cmd_Fr_Delete_Click(object sender, EventArgs e)
        {
            GridView[] grid_Array = { grd_Quotation_View, grd_Cost_View };
            int grid_Seq = 0;

            switch (tab_Con_2.SelectedTabPageIndex)
            {
                case 0: grid_Seq = 0; break;
                case 1: grid_Seq = 1; break;
            }

            grid_Array[grid_Seq].DeleteRow(grid_Array[grid_Seq].FocusedRowHandle);
        }

        private void cbo_Fr_Curr_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //===== 환율 GET
            if (cbo_Fr_Curr.Text != "KRW")
                txt_Fr_Exc_Rate.Text = get_ExChange(cbo_Fr_Curr.Text.Trim());
            else
                txt_Fr_Exc_Rate.Text = "1";

        }

        private void cbo_Fr_Curr_Leave(object sender, EventArgs e)
        {
            //===== 환율 GET
            if (cbo_Fr_Curr.Text != "KRW")
                txt_Fr_Exc_Rate.Text = get_ExChange(cbo_Fr_Curr.Text.Trim());
            else
                txt_Fr_Exc_Rate.Text = "1";
        }

        public string get_ExChange(string sArg_Curr)
        {
            string sExc_Rate = null;

            //=====
            if (sArg_Curr.Trim() == "")
                return "0";

            //=====
            dt_2 = f_co_exchange.get_Exchange(Common.GetSystemDate().ToString().Trim(), sArg_Curr.Trim(), 1);

            if (dt_2.Rows.Count > 0)
            {
                sExc_Rate = dt_2.Rows[0]["tt_buying"].ToString();
            }
            dt_2.Dispose();

            return sExc_Rate;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();
            pop_PIC_ID.ClosePopup();
            pop_POL.ClosePopup();
            pop_POD.ClosePopup();
            pop_Fr_Frt_Code.ClosePopup();
            pop_Fr_Cust_ID.ClosePopup();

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
                case "[ FREIGHT CODE ]": { pop_Fr_Frt_Code.Text = sCode; break; }
                case "[ CUSTOMER / PARTNER CODE ]": { pop_Fr_Cust_ID.Text = sCode; break; }
                case "[ CUSTOMER PIC ]": { pop_PIC_ID.Text = sCode; break; }
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ POL AIR PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD AIR PORT CODE ]": { pop_POD.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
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
                    case "[ FREIGHT CODE ]": { search_Code_Grid_View("FRT_CODE LIKE", "FRT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER / PARTNER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ CUSTOMER PIC ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }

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

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);
            }
        }

        private void txt_Quotation_No_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (txt_Quotation_No.Text.Trim() == "") return;

            if (e.KeyCode == Keys.Enter)
            {
                cmd_Search_Click(null, null);
            }
        }

        private void txt_Fr_Package_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_Fr_Rate.Text.Trim() == "") txt_Fr_Rate.Text = "0";
            if (txt_Fr_Exc_Rate.Text.Trim() == "") txt_Fr_Exc_Rate.Text = "0";
            if (txt_Fr_Package.Text.Trim() == "") txt_Fr_Package.Text = "0";

            txt_Fr_Amount.Text = (double.Parse(txt_Fr_Rate.Text.Trim()) * double.Parse(txt_Fr_Exc_Rate.Text.Trim()) * double.Parse(txt_Fr_Package.Text.Trim())).ToString();
        }

        private void grd_Quotation_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "exc_rate" || e.Column.FieldName == "qty" || e.Column.FieldName == "rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,##0.00}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "amount")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_Cost_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "exc_rate" || e.Column.FieldName == "qty")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,##0.00}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "amount")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void pop_PIC_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_cust_1.get_Full_CUST1(pop_Cust_ID.Text.Trim());
            grd_Help1_View.Columns[0].FieldName = "seq";
            grd_Help1_View.Columns[1].FieldName = "pic_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER PIC ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_PIC_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_PIC_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_PIC_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_PIC_ID.Text == "")
            {
                txt_PIC_Name.Text = "";
                return;
            }

            //=====
            dt_1 = f_co_cust_1.get_SEQ_CUST1(pop_Cust_ID.Text.Trim(), pop_PIC_ID.Text.Trim());

            if (dt_1.Rows.Count > 0)
            {
                txt_PIC_Name.Text = dt_1.Rows[0]["PIC_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer PIC Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_PIC_ID.Text = "";
                txt_PIC_Name.Text = "";
            }
            dt_1.Dispose();
        }

        private void grd_Quotation_Print_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "exc_rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,##0.00}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "amount" || e.Column.FieldName == "qty" || e.Column.FieldName == "rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_L_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "exc_rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,##0.00}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "amount" || e.Column.FieldName == "qty" || e.Column.FieldName == "rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void grd_O_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            string sTemp = "";

            if (e.Column.FieldName == "exc_rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,##0.00}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "amount" || e.Column.FieldName == "qty" || e.Column.FieldName == "rate")
            {
                sTemp = e.DisplayText;
                if (sTemp == "")
                    sTemp = "0";

                if (char.IsDigit(sTemp, 0)) e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void frmQuotation_Input_Load(object sender, EventArgs e)
        {
            //=====
            string Container_Type = "";
            string Container_Unit = "";

            dr_1 = f_co_container_type.get_ContainerType("Y");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    Container_Type = dr_1["c_code"].ToString().Trim();
                    cbo_Fr_Unit.Properties.Items.Add(Container_Type);
                }
            }

            dr_1.Close();

            dr_1 = f_om_unit.get_UNIT();
            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    Container_Unit = dr_1["pkg_unit"].ToString().Trim();
                    cbo_Fr_Unit.Properties.Items.Add(Container_Unit);
                }
            }
            dr_1.Close();

            cbo_Fr_Unit.Properties.Sorted = true;
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text.Trim() == "")
            {
                cbo_Ship_Method.Focus();
                return;
            }

            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            if (cbo_Ship_Method.Text.Trim() == "")
            {
                cbo_Ship_Method.Focus();
                return;
            }

            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "") { txt_POL.Text = ""; return; }

            //=====
            switch (cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export":
                    //=====
                    dt_1 = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());

                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("SEA Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POL.Text = "";
                        txt_POL.Text = "";
                    }
                    break;
                case "Ocean Import":
                    //=====
                    dt_1 = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());

                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("SEA Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POL.Text = "";
                        txt_POL.Text = "";
                    }
                    break;
                case "Air Export":
                    //=====
                    dt_1 = f_co_air_port.get_AIR_Port(pop_POL.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("Air Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POL.Text = "";
                        txt_POL.Text = "";
                    }
                    break;
                case "Air Import":
                    //=====
                    dt_1 = f_co_air_port.get_AIR_Port(pop_POL.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POL.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("Air Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POL.Text = "";
                        txt_POL.Text = "";
                    }
                    break;
            }

          
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "") { txt_POD.Text = ""; return; }

            //=====
            switch (cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export":
                    //=====
                    dt_1 = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());

                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("SEA Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POD.Text = "";
                        txt_POD.Text = "";
                    }
                    break;
                case "Ocean Import":
                    //=====
                    dt_1 = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());

                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("SEA Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POD.Text = "";
                        txt_POD.Text = "";
                    }
                    break;
                case "Air Export":
                    //=====
                    dt_1 = f_co_air_port.get_AIR_Port(pop_POD.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POD.Text = "";
                        txt_POD.Text = "";
                    }
                    break;
                case "Air Import":
                    //=====
                    dt_1 = f_co_air_port.get_AIR_Port(pop_POD.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        txt_POD.Text = dt_1.Rows[0]["PORT_NAME"].ToString();
                    }
                    else
                    {
                        XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_POD.Text = "";
                        txt_POD.Text = "";
                    }
                    break;
            }
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            switch ( cbo_Ship_Method.Text.Trim() )
            {
                case "Ocean Export":
                    dt_1 = f_co_sea_port.get_SEA_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POL SEA PORT CODE ]";
                    break;
                case "Ocean Import": 
                    dt_1 = f_co_sea_port.get_SEA_Port(); 
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POL SEA PORT CODE ]";
                    break;
                case "Air Export":
                    dt_1 = f_co_air_port.get_AIR_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    grd_Help1.DataSource = dt_1;
                    lbl_Title.Text = "[ POL AIR PORT CODE ]";
                    break;
                case "Air Import":
                    dt_1 = f_co_air_port.get_AIR_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    grd_Help1.DataSource = dt_1;
                    lbl_Title.Text = "[ POL AIR PORT CODE ]";
                    break;
            }
            
            grd_Help1.DataSource = dt_1;
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            switch (cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export":
                    dt_1 = f_co_sea_port.get_SEA_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POD SEA PORT CODE ]";
                    break;
                case "Ocean Import":
                    dt_1 = f_co_sea_port.get_SEA_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POD SEA PORT CODE ]";
                    break;
                case "Air Export":
                    dt_1 = f_co_air_port.get_AIR_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POD AIR PORT CODE ]";
                    break;
                case "Air Import":
                    dt_1 = f_co_air_port.get_AIR_Port();
                    grd_Help1_View.Columns[0].FieldName = "port_id";
                    grd_Help1_View.Columns[1].FieldName = "port_name";
                    lbl_Title.Text = "[ POD AIR PORT CODE ]";
                    break;
            }

            grd_Help1.DataSource = dt_1;
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cbo_Ship_Method_TextChanged(object sender, EventArgs e)
        {
            switch (cbo_Ship_Method.Text.Trim())
            {
                case "Ocean Export":
                    grd_Quotation_View.Columns["qty"].Caption = "QTY";
                    cbo_Cargo_Type.Text = "";
                    lbl_Cargo_Type.Visible = true;
                    cbo_Cargo_Type.Visible = true;
                    break;
                case "Ocean Import":
                    grd_Quotation_View.Columns["qty"].Caption = "QTY";
                    cbo_Cargo_Type.Text = "";
                    lbl_Cargo_Type.Visible = true;
                    cbo_Cargo_Type.Visible = true;
                    break;
                case "Air Export":
                    grd_Quotation_View.Columns["qty"].Caption = "KG/QTY";
                    cbo_Cargo_Type.Text = "T";
                    lbl_Cargo_Type.Visible = false;
                    cbo_Cargo_Type.Visible = false;
                    break;
                case "Air Import":
                    grd_Quotation_View.Columns["qty"].Caption = "KG/QTY";
                    cbo_Cargo_Type.Text = "T";
                    lbl_Cargo_Type.Visible = false;
                    cbo_Cargo_Type.Visible = false;
                    break;
            }
        }

        private void cbo_Curr_Leave(object sender, EventArgs e)
        {
            //===== 환율 GET
            if (cbo_Curr.Text != "KRW")
                txt_Exc_Rate.Text = get_ExChange(cbo_Curr.Text.Trim());
            else
                txt_Exc_Rate.Text = "1";
        }

        private void cbo_Curr_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            //===== 환율 GET
            if (cbo_Curr.Text != "KRW")
                txt_Exc_Rate.Text = get_ExChange(cbo_Curr.Text.Trim());
            else
                txt_Exc_Rate.Text = "1";
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            Keys key = keyData;

            switch (key)
            {
                case Keys.F3:
                    if ((keyData) != 0)
                    {
                        cmd_Save_Click(null, null);
                        return true;
                    }
                    break;
                case Keys.F4:
                    if ((keyData) != 0)
                    {
                        cmd_Delete_Click(null, null);
                        return true;
                    }
                    break;
                case Keys.F5:
                     if ((keyData) != 0)
                    {
                        Form_Clear();
                        return true;
                    }
                    break;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void rep_Fr_Rate_Leave(object sender, EventArgs e)
        {
            Leave_Amount();
        }

        private void rep_Fr_Qty_Leave(object sender, EventArgs e)
        {
            Leave_Amount();
        }

        private void Leave_Amount()
        {
            //=====
            string sRate = "0", sQty = "0", sExc_Rate = "0";
            double dAmount_Cell = 0;

            sRate = grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "rate").ToString().Trim();
            if (sRate == "") sRate = "0";

            sQty = grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "qty").ToString().Trim();
            if (sQty == "") sQty = "0";

            sExc_Rate = grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "exc_rate").ToString().Trim();
            if (sExc_Rate == "") sExc_Rate = "0";

            dAmount_Cell = ((double.Parse(sRate) * (double.Parse(sQty) * double.Parse(sExc_Rate))));

            grd_Quotation_View.SetRowCellValue(grd_Quotation_View.FocusedRowHandle, "amount", string.Format("{0:#,###}", dAmount_Cell));

            grd_Quotation.RefreshDataSource();
            grd_Quotation_View.RefreshData();

        }

        private void rep_Fr_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void rep_Fr_Qty_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Fr_Rate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Fr_Package_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void txt_Fr_Amount_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Common.p_Check_Number(e.KeyChar)) e.Handled = true;
        }

        private void rep_Fr_Currency_Leave(object sender, EventArgs e)
        {
            if (cbo_Curr.Text.Trim() == grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "curr").ToString().Trim())
            {
                grd_Quotation_View.SetRowCellValue(grd_Quotation_View.FocusedRowHandle, "exc_rate", txt_Exc_Rate.Text.Trim());
            }
            else
            {
                if (grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "curr").ToString().Trim() != "KRW")
                {
                    grd_Quotation_View.SetRowCellValue(grd_Quotation_View.FocusedRowHandle, "exc_rate", "1");
                }
                else
                {
                    grd_Quotation_View.SetRowCellValue(grd_Quotation_View.FocusedRowHandle, "exc_rate", get_ExChange(grd_Quotation_View.GetRowCellValue(grd_Quotation_View.FocusedRowHandle, "curr").ToString().Trim()));
                }
            }

            grd_Quotation.RefreshDataSource();
            grd_Quotation_View.RefreshData();
        }

        private void cbo_Fr_Unit_Leave(object sender, EventArgs e)
        {
            //=====
            if (txt_Fr_Rate.Text.Trim() == "") txt_Fr_Rate.Text = "0";
            if (txt_Fr_Exc_Rate.Text.Trim() == "") txt_Fr_Exc_Rate.Text = "0";
            if (txt_Fr_Package.Text.Trim() == "") txt_Fr_Package.Text = "0";

            txt_Fr_Amount.Text = (double.Parse(txt_Fr_Rate.Text.Trim()) * double.Parse(txt_Fr_Exc_Rate.Text.Trim()) * double.Parse(txt_Fr_Package.Text.Trim())).ToString();
        }

        private void cbo_Fr_Gubun_PC_Leave(object sender, EventArgs e)
        {
            //if (pop_Fr_Frt_Code.Text.Trim() == "")
            //{
            //    pop_Fr_Frt_Code.Focus();
            //    return;
            //}
            //bool bCheck_Depo = false;

            ////=====
            //bCheck_Depo = F_LOGIS_CODE.SQL.f_co_freight.check_Freight_Depo(pop_Fr_Frt_Code.Text.Trim());

            //if (bCheck_Depo == true)
            //{
            //    if (cbo_Fr_Gubun_PC.Text.Trim() != "C")
            //    {
            //        XtraMessageBox.Show("Freight Code Not Prepaid...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        pop_Fr_Frt_Code.Text = "";
            //        txt_Fr_Frt_Name.Text = "";
            //        pop_Fr_Frt_Code.Focus();
            //    }
            //}
            //else
            //{
            //    if (cbo_Fr_Gubun_PC.Text.Trim() != "P")
            //    {
            //        XtraMessageBox.Show("Freight Code Not Collect...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //        pop_Fr_Frt_Code.Text = "";
            //        txt_Fr_Frt_Name.Text = "";
            //        pop_Fr_Frt_Code.Focus();
            //    }
            //}
        }

        private void cbo_Fr_Type_TextChanged(object sender, EventArgs e)
        {
            if (cbo_Fr_Type.Text.Trim() == "") return;

            if (cbo_Ship_Method.Text.Trim() == "Air Export" || cbo_Ship_Method.Text.Trim() == "Air Import")
            {
                //=====
                switch (cbo_Fr_Type.Text.Trim())
                {
                    case "F":
                        lbl_Qty_KG.Text = "KG";
                        txt_Fr_Package.Enabled = true;
                        txt_Fr_Package.Text = "";
                        txt_Fr_Package.BackColor = Color.White;
                        cbo_Fr_Unit.Enabled = false;
                        break;
                    case "L":
                        lbl_Qty_KG.Text = "QTY";
                        txt_Fr_Package.Enabled = false;
                        txt_Fr_Package.Text = "1";
                        txt_Fr_Package.BackColor = Color.FromArgb(224, 224, 224);
                        cbo_Fr_Unit.Enabled = true;
                        break;
                    case "O":
                        lbl_Qty_KG.Text = "QTY";
                        txt_Fr_Package.Enabled = false;
                        txt_Fr_Package.Text = "1";
                        txt_Fr_Package.BackColor = Color.FromArgb(224, 224, 224);
                        cbo_Fr_Unit.Enabled = true;
                        break;
                    default:
                        cbo_Fr_Type.Focus();
                        break;
                }
            }
            else
            {
                lbl_Qty_KG.Text = "Quantity";
                cbo_Fr_Unit.Enabled = true;
            }
        }

        private void up()
        {
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_Quotation_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index <= 0) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index - 1);

            for (int i = 0; i < 13; i++)
            {
                object val1 = row1[OrderFieldName[i]];
                object val2 = row2[OrderFieldName[i]];
                row1[OrderFieldName[i]] = val2;
                row2[OrderFieldName[i]] = val1;
            }

            view.FocusedRowHandle = index - 1;
        }

        private void down()
        {
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_Quotation_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index >= view.DataRowCount - 1) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index + 1);

            for (int i = 0; i < 13; i++)
            {
                object val1 = row1[OrderFieldName[i]];
                object val2 = row2[OrderFieldName[i]];
                row1[OrderFieldName[i]] = val2;
                row2[OrderFieldName[i]] = val1;
            }

            view.FocusedRowHandle = index + 1;
        }

        private void grd_Quotation_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F11)
            {
                up();
            }

            if (e.KeyCode == Keys.F12)
            {
                down();
            }
        }

        private void cmdSearch_1_Click(object sender, EventArgs e)
        {
            //=====
            frmQuotation_Search_View _frm = new frmQuotation_Search_View(this);

            _frm.ShowDialog();
        }

        private void cmd_Basic_Rate_Click(object sender, EventArgs e)
        {
            //=====
            /*
              Ocean Export
              Ocean Import
              Air Export
              Air Import
            */

            //=====
            int iRowHandle = 0;
            string sFCL_LCL = "";

            if (cbo_Ship_Method.Text.Trim() == "")
            {
                cbo_Ship_Method.Focus(); 
                return;
            }

            if (cbo_Cargo_Type.Text.Trim() == "")
            {
                cbo_Cargo_Type.Focus();
                return;
            }

            //=====
            sFCL_LCL = cbo_Cargo_Type.Text.Trim();

            //=====
            switch (sFCL_LCL)
            {
                case "FCL": sFCL_LCL = "F"; break;
                case "LCL": sFCL_LCL = "L"; break;
            }

            //=====
            switch( cbo_Ship_Method.Text.Trim() )
            {
                case "Ocean Export": dt_1 = f_sl_quo_basis_1.get_Basis_Rate("'SE', 'SS'", "'" + sFCL_LCL + "'" + "," + "'A'"); break;
                case "Ocean Import": dt_1 = f_sl_quo_basis_1.get_Basis_Rate("'SS'", "'" + sFCL_LCL + "'" + "," + "'A'"); break;
                case "Air Export": dt_1 = f_sl_quo_basis_1.get_Basis_Rate("'AA'", "''"); break;
                case "Air Import": dt_1 = f_sl_quo_basis_1.get_Basis_Rate("'AA'", "''"); break;
            }

            for (int i = 0; i < dt_1.Rows.Count; i++)
            {
                grd_Quotation_View.AddNewRow();

                iRowHandle = grd_Quotation_View.GetRowHandle(grd_Quotation_View.DataRowCount);

                if (grd_Quotation_View.IsNewItemRow(iRowHandle))
                {
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "seq", (grd_Quotation_View.DataRowCount + 1).ToString("00"));
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "frt_code", dt_1.Rows[i]["frt_code"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "frt_name", dt_1.Rows[i]["frt_name"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "flo", dt_1.Rows[i]["quo_gubun"].ToString().Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "gubun_pc", "P");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "curr", "");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "rate", "");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "qty", "");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "unit", "");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "amount", "");
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "cust_id", pop_Cust_ID.Text.Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "cust_name", txt_Cust_Name.Text.Trim());
                    grd_Quotation_View.SetRowCellValue(iRowHandle, "remark", "");
                }
            }

            grd_Quotation_View.RefreshData();


        }

        private void txt_Exc_Rate_KeyDown(object sender, KeyEventArgs e)
        {
            string sRate = "", sQty = "";

            //=====
            if (e.KeyCode == Keys.Enter)
            {
                for (int i = 0; i < grd_Quotation_View.DataRowCount; i++)
                {
                    if (grd_Quotation_View.GetRowCellValue(i, "curr").ToString().Trim() == cbo_Curr.Text.Trim())
                    {
                        sRate = grd_Quotation_View.GetRowCellValue(i, "rate").ToString().Trim();
                        sQty = grd_Quotation_View.GetRowCellValue(i, "qty").ToString().Trim();

                        grd_Quotation_View.SetRowCellValue(i, "exc_rate", txt_Exc_Rate.Text.Trim());
                        grd_Quotation_View.SetRowCellValue(i, "amount", (double.Parse(sRate) * double.Parse(sQty) * double.Parse(txt_Exc_Rate.Text.Trim())));
                        
                    }
                }

                grd_Quotation_View.RefreshData();
                grd_Quotation.RefreshDataSource();
            }
        }
    }
}