using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.Form;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmRate_Search_1 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable dt_POPUP = new DataTable();

        Point PanelMouseDownLocation;

        public frmRate_Search_1()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("pol_name", typeof(string));
            _tbl.Columns.Add("pod_name", typeof(string));
            _tbl.Columns.Add("liner_name", typeof(string));
            _tbl.Columns.Add("l_salesman", typeof(string));
            _tbl.Columns.Add("sc_no", typeof(string));

            _tbl.Columns.Add("rate_kind", typeof(string));
            _tbl.Columns.Add("rate_kind_ptn_name", typeof(string));
            _tbl.Columns.Add("rate_kind_console_name", typeof(string));
            
            _tbl.Columns.Add("20ft", typeof(double));
            _tbl.Columns.Add("40ft", typeof(double));
            _tbl.Columns.Add("40hc", typeof(double));
            _tbl.Columns.Add("cntr_type", typeof(string));
            _tbl.Columns.Add("start_date", typeof(string));
            _tbl.Columns.Add("end_date", typeof(string));
            _tbl.Columns.Add("remarks", typeof(string));
            _tbl.Columns.Add("write_by", typeof(string));
            _tbl.Columns.Add("rate_number", typeof(string));
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("liner_code", typeof(string));

            return _tbl;
        }

        private void pop_Carr_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer("CODE", "LINER");

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CARRIER/LINER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_Carr.Text.Trim() != "")
            {
                txt_DESC.Text = pop_Carr.Text.Trim();
            }
        }

        private void pop_POL_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();
            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POL SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POL.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POL.Text.Trim();
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSearch_Flag = "", sCurr_Date, sChk_Expired;
            string sPOL_Name, sPOD_Name, sLiner_Code, sLiner_Name, sL_SalesMan, sSC_No, s20ft, s40ft, s40hc, sCont_Type, sStart_Date, sEnd_Date, sRemarks, sWriteBy, sRate_Number, sSeq;
            string sRate_Kind, sRate_Kind_Name, sPTN_ID, sPTN_Name, sConsol_Name;

            //=====
            if (dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "") == "")
            {
                XtraMessageBox.Show("조회 Current Date 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            if (pop_Carr.Text.Trim() == "" && pop_POL.Text.Trim() == "" && pop_POD.Text.Trim() == "") sSearch_Flag = "ALL";
            if (pop_Carr.Text.Trim() != "" && pop_POL.Text.Trim() == "" && pop_POD.Text.Trim() == "") sSearch_Flag = "LINER";
            if (pop_Carr.Text.Trim() != "" && pop_POL.Text.Trim() != "" && pop_POD.Text.Trim() == "") sSearch_Flag = "LINER + POL";
            if (pop_Carr.Text.Trim() != "" && pop_POL.Text.Trim() == "" && pop_POD.Text.Trim() != "") sSearch_Flag = "LINER + POD";
            if (pop_Carr.Text.Trim() != "" && pop_POL.Text.Trim() != "" && pop_POD.Text.Trim() != "") sSearch_Flag = "LINER + POL + POD";
            if (pop_Carr.Text.Trim() == "" && pop_POL.Text.Trim() != "" && pop_POD.Text.Trim() == "") sSearch_Flag = "POL";
            if (pop_Carr.Text.Trim() == "" && pop_POL.Text.Trim() == "" && pop_POD.Text.Trim() != "") sSearch_Flag = "POD";
            if (pop_Carr.Text.Trim() == "" && pop_POL.Text.Trim() != "" && pop_POD.Text.Trim() != "") sSearch_Flag = "POL + POD";

            if (sSearch_Flag == "")
            {
                XtraMessageBox.Show("조회 조건이 충분하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            //=====
            SplashScreenManager.ShowForm(this, typeof(F_LOGIS_CODE.WaitForm1), true, true, false); Application.DoEvents();
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SqlDataReader dr_1 = null, dr_2 = null;

            //=====
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            grd_List_View.OptionsView.ShowGroupPanel = false;
            chk_Hide.Checked = true;
            chk_Rele_Group.Checked = true;

            pnl_Sales_Info.Visible = false;

            sCurr_Date = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");

            if (chk_Expired.Checked == true)
                sChk_Expired = "Y";
            else
                sChk_Expired = "";

            //=====
            dr_1 = f_om_rate.search_Rate_FCL(sCurr_Date, pop_Carr.Text.Trim(), pop_POL.Text.Trim(), pop_POD.Text.Trim(), sSearch_Flag, sChk_Expired, pop_W_ID.Text.Trim(), 
                                             txt_Rate_No.Text.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sRate_Kind_Name = ""; sCont_Type = ""; sPTN_Name = "";

                    //=====
                    sRate_Number = dr_1["RATE_NUMBER"].ToString().Trim();
                    sSeq = dr_1["SEQ"].ToString().Trim();

                    sPOL_Name = dr_1["POL_NAME"].ToString().Trim();
                    sPOD_Name = dr_1["POD_NAME"].ToString().Trim();
                    sLiner_Code = dr_1["LINER_ID"].ToString().Trim();
                    sLiner_Name = dr_1["LINER_NAME"].ToString().Trim();
                    sL_SalesMan = dr_1["L_SALESMAN"].ToString().Trim();
                    sSC_No = dr_1["SC_NUMBER"].ToString().Trim();
                    
                    sRate_Kind = dr_1["RATE_KIND"].ToString().Trim();
                    if (sRate_Kind == "D") sRate_Kind_Name = "LINER";
                    if (sRate_Kind == "P") sRate_Kind_Name = "PARTNER";
                    if (sRate_Kind == "C") sRate_Kind_Name = "CONSOLE";

                    sPTN_ID = dr_1["PARTNER_ID"].ToString().Trim();
                    sPTN_Name = dr_1["PARTNER_NAME"].ToString().Trim();

                    sConsol_Name = dr_1["CONSOLE_NAME"].ToString().Trim();

                    s20ft = dr_1["CNTR_20FT"].ToString().Trim();
                    s40ft = dr_1["CNTR_40FT"].ToString().Trim();
                    s40hc = dr_1["CNTR_40HC"].ToString().Trim();

                    sCont_Type = dr_1["CNTR_TYPE"].ToString().Trim();
                    if (sCont_Type == "R") sCont_Type = "DRY";
                    if (sCont_Type == "G") sCont_Type = "RF";

                    sStart_Date = dr_1["EXP_START_DT"].ToString().Trim();
                    sEnd_Date = dr_1["EXP_END_DT"].ToString().Trim();
                    
                    sRemarks = dr_1["REMARKS"].ToString().Trim();
                    if (dr_1["REMARKS"].ToString().Trim() == "")
                    {
                        dr_2 = f_om_rate_remark.get_Rate_Remark(sRate_Number);
                        if (dr_2.HasRows)
                        {
                            dr_2.Read();

                            sRemarks = dr_2["REMARKS"].ToString().Trim();
                        }
                        dr_2.Close();
                    }

                    sWriteBy = dr_1["W_ID"].ToString().Trim();

                    display_Grid_DataSet(sRate_Number, sSeq, sPOL_Name, sPOD_Name, sLiner_Code, sLiner_Name, sL_SalesMan, sSC_No, sRate_Kind_Name, sPTN_Name, sConsol_Name, s20ft, s40ft, s40hc,
                                         sCont_Type, sStart_Date, sEnd_Date, sRemarks, sWriteBy);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;

            if (rad_Liner_POD_POL.Checked == true)
            {
                grd_List_View.Columns["liner_name"].GroupIndex = 1;
                grd_List_View.Columns["pol_name"].GroupIndex = 2;
                grd_List_View.Columns["pod_name"].GroupIndex = 3;
            }

            if (rad_POD_Liner.Checked == true)
            {
                grd_List_View.Columns["pod_name"].GroupIndex = 1;
                grd_List_View.Columns["liner_name"].GroupIndex = 2;
            }

            if (rad_POL_Liner.Checked == true)
            {
                grd_List_View.Columns["pol_name"].GroupIndex = 1;
                grd_List_View.Columns["liner_name"].GroupIndex = 2;
            }

            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
            SplashScreenManager.CloseForm(false);
        }

        private void display_Grid_DataSet(string sArg_Rate_Number, string sArg_Seq, string sArg_POL_Name, string sArg_POD_Name, string sArg_Liner_Code, string sArg_Liner_Name, string sArg_L_Sales_Man, 
                                          string sArg_SC_No, string sArg_Rate_Kind_Name, string sArg_PTN_Name, string sArg_Consol_Name, string sArg_20ft, string sArg_40ft, 
                                          string sArg_40hc, string sArg_Cont_Type, string sArg_Start_Date, string sArg_End_Date, string sArg_Remarks, string sArg_WriteBy)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["rate_number"] = sArg_Rate_Number;
            dt_row["seq"] = sArg_Seq;
            dt_row["pol_name"] = sArg_POL_Name;
            dt_row["pod_name"] = sArg_POD_Name;
            dt_row["liner_code"] = sArg_Liner_Code;
            dt_row["liner_name"] = sArg_Liner_Name;
            dt_row["l_salesman"] = sArg_L_Sales_Man;

            dt_row["sc_no"] = sArg_SC_No;
            dt_row["rate_kind"] = sArg_Rate_Kind_Name;
            dt_row["rate_kind_ptn_name"] = sArg_PTN_Name;
            dt_row["rate_kind_console_name"] = sArg_Consol_Name;

            if (sArg_20ft != "") dt_row["20ft"] = sArg_20ft;
            if (sArg_40ft != "") dt_row["40ft"] = sArg_40ft;
            if (sArg_40hc != "") dt_row["40hc"] = sArg_40hc;
            dt_row["cntr_type"] = sArg_Cont_Type;

            dt_row["start_date"] = Common.convert_8_DateTime(sArg_Start_Date);
            dt_row["end_date"] = Common.convert_8_DateTime(sArg_End_Date);
            dt_row["remarks"] = sArg_Remarks;
            dt_row["write_by"] = sArg_WriteBy;
            
            _tbl.Rows.Add(dt_row);
        }

        private void frmRate_Search_1_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = Common.comVarUserDate;
        }

        private void chk_Hide_Click(object sender, EventArgs e)
        {
            //=====
            if (chk_Hide.Checked == true)
                grd_List_View.OptionsView.ShowGroupPanel = true;
            else
                grd_List_View.OptionsView.ShowGroupPanel = false;

            Application.DoEvents();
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

        private void chk_Rele_Group_Click(object sender, EventArgs e)
        {
            //=====
            if (chk_Rele_Group.Checked == true)
            {
                grd_List_View.ClearGrouping();
            }
            else
            {
                grd_List_View.Columns["liner_name"].GroupIndex = 1;
                grd_List_View.Columns["pol_name"].GroupIndex = 2;
                grd_List_View.Columns["pod_name"].GroupIndex = 3;
            }

            Application.DoEvents();
        }

        private void pop_Carr_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Carr.Properties.PopupControl = pop_Help1;
        }

        private void pop_Carr_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Carr.Text == "")
            {
                txt_Carr_Name.Text = "";
                //pop_Agent.Focus();
                return;
            }

            //=====
            dt_POPUP = f_co_customer.get_Customer(pop_Carr.Text.Trim());
            if (dt_POPUP.Rows.Count > 0)
            {
                txt_Carr_Name.Text = dt_POPUP.Rows[0]["CUST_ENAME"].ToString();
                //pop_Agent.Focus();
            }
            else
            {
                XtraMessageBox.Show("Liner Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Carr.Text = "";
                txt_Carr_Name.Text = "";
                //pop_Carr.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ SHPR/CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POL SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DELIVERY SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CARRIER/LINER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CO-LOAD CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POL AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ POD AGENT CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ OP PIC USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ SHED UP CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SHED DOWN CODE ]": { search_Code_Grid_View("SHED_ID LIKE", "SHED_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ TRUCKER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ TRUCKER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CLEARANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ INSURANCE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CUSTOMER PIC CODE ]": { search_Code_Grid_View("SEQ LIKE", "PIC_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CNEE CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(), "FOUR"); break; }
                    case "[ CUSTOMS OFFICE ]": { search_Code_Grid_View("CUST_H_ID LIKE", "CUST_H_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    default: { break; }
                }
            }

            if (e.KeyCode == Keys.Down)
            {
                grd_Help1_View.Focus();
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4,
                                           string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "TWO":
                    //=====
                    DataRow[] dr_Imsi_1 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    //=====
                    DataRow[] dr_Imsi_2 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "FOUR":
                    //=====
                    DataRow[] dr_Imsi_3 = dt_POPUP.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                          sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");


                    if (dr_Imsi_3.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_3.CopyToDataTable();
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
                case "[ POL SEA PORT CODE ]": { pop_POL.Text = sCode; break; }
                case "[ POD SEA PORT CODE ]": { pop_POD.Text = sCode; break; }
                case "[ CARRIER/LINER CODE ]": { pop_Carr.Text = sCode; break; }
                case "[ USER CODE ]": { pop_W_ID.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void pop_POL_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POL.Properties.PopupControl = pop_Help1;
        }

        private void pop_POL_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POL.Text == "") { txt_POL_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port(pop_POL.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POL_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("POL Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POL.Text = "";
                txt_POL_Name.Text = "";
                //pop_POL.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_POD_Enter(object sender, EventArgs e)
        {
            //=====
            pop_POD.Properties.PopupControl = pop_Help1;
        }

        private void pop_POD_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_POD.Text == "") { txt_POD_Name.Text = ""; return; }

            dt_POPUP = f_co_sea_port.get_SEA_Port(pop_POD.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_POD_Name.Text = dt_POPUP.Rows[0]["PORT_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_POD.Text = "";
                txt_POD_Name.Text = "";
                //pop_POD.Focus();
            }
            dt_POPUP.Dispose();
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POD SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_POD.Text.Trim() != "")
            {
                txt_DESC.Text = pop_POD.Text.Trim();
            }
        }

        private void cmd_FCL_Rate_Input_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            frmRate_Input_FCL _frm = new frmRate_Input_FCL();
            _frm.MdiParent = this.MdiParent;
            _frm.Show();

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sRate_Number, sSeq, sField_Name, sLiner_Code = "", sLiner_Name = "", sSales_Man = "", sTel = "", sFax = "", sEMail = "";

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                //=====
                sLiner_Code = grd_List_View.GetRowCellValue(iRowHandle, "liner_code").ToString();

                //=====
                if (sField_Name == "l_salesman")
                {
                    //=====
                    txt_Liner_Name.Text = ""; txt_Liner_SalesMan.Text = ""; txt_Tel.Text = ""; txt_FAX.Text = ""; txt_HP.Text = ""; txt_EMail.Text = "";

                    sLiner_Name = grd_List_View.GetRowCellValue(iRowHandle, "liner_name").ToString();
                    sSales_Man = grd_List_View.GetRowCellValue(iRowHandle, "l_salesman").ToString();

                    //=====
                    SqlDataReader dr_1 = f_co_cust_1.get_CUST1_Info(sLiner_Code, sSales_Man);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        sTel = dr_1["PIC_TEL"].ToString().Trim();
                        sFax = dr_1["PIC_FAX"].ToString().Trim();
                        sEMail = dr_1["PIC_MAIL"].ToString().Trim();
                    }
                    dr_1.Close();

                    pnl_Sales_Info.Location = new Point(540, 163);
                    pnl_Sales_Info.Visible = true;

                    txt_Liner_Name.Text = sLiner_Name;
                    txt_Liner_SalesMan.Text = sSales_Man;
                    txt_Tel.Text = sTel;
                    txt_FAX.Text = sFax;
                    txt_EMail.Text = sEMail;

                    return;
                }

                if (sField_Name == "liner_name")
                {
                    //=====
                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    frmCustomer _frm_Customer = new frmCustomer();
                    _frm_Customer.MdiParent = this.MdiParent;
                    _frm_Customer.Show();
                    _frm_Customer.txt_Customer_ID.Text = sLiner_Code;
                    _frm_Customer.cmdSearch_Click(null, null);

                    Cursor.Current = Cursors.Default; Application.DoEvents();

                    return;
                }
                
                //=====
                sRate_Number = grd_List_View.GetRowCellValue(iRowHandle, "rate_number").ToString();
                sSeq = grd_List_View.GetRowCellValue(iRowHandle, "seq").ToString();

                frmRate_Input_FCL _frm = new frmRate_Input_FCL();
                _frm.MdiParent = this.MdiParent;
                _frm.Show();
                _frm.txt_Rate_Number.Text = sRate_Number;
                _frm.txt_Seq.Text = sSeq;
                Application.DoEvents();

                _frm.cmd_Search_Click(null, null);
                
            }
        }

        private void pnl_Sales_Info_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Sales_Info_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Sales_Info.Left += e.X - PanelMouseDownLocation.X;
                pnl_Sales_Info.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_C_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Sales_Info.Visible = false;
        }

        private void dtm_Date1_Leave(object sender, EventArgs e)
        {
            //=====
            if (dtm_Date1.Text != "")
            {
                if (dtm_Date1.Text.Substring(0, 1) == "0" || dtm_Date1.Text.Substring(0, 1) == "_") dtm_Date1.EditValue = null;
            }
        }

        private void pop_W_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_W_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_W_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_W_ID.Text == "") { txt_W_Name.Text = ""; return; }

            //=====
            dt_POPUP = f_co_user.Get_USER(pop_W_ID.Text.Trim());

            if (dt_POPUP.Rows.Count > 0)
            {
                txt_W_Name.Text = dt_POPUP.Rows[0]["USER_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_W_ID.Text = "";
                txt_W_Name.Text = "";
            }
            dt_POPUP.Dispose();
        }

        private void pop_W_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_user.Get_USER_1(" '11', '13', '14', '25', '10', '30', '50' ");
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            if (pop_W_ID.Text.Trim() != "")
            {
                txt_DESC.Text = pop_W_ID.Text.Trim();
            }
        }

        
        



    }
}