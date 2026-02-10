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
using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraSplashScreen;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmSales_Search : DevExpress.XtraEditors.XtraForm
    {
        //=====
        frmSales_Input_old frmSales_Input_old = null;

        //=====
        DataTable dt_1;
        SqlDataReader dr_1;
        DataTable _tbl = new DataTable();
        DataTable _tbl_1 = new DataTable();
        DataTable _tbl_2 = new DataTable();
        DataTable _tbl_I_Cust = new DataTable();

        string sDBO_Set = "";

        //=====
        Point PanelMouseDownLocation;
        Point PanelMouseDownLocation_1;

        public frmSales_Search()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable();
            grd_S_List.DataSource = CreateTable_1();
            grd_D_List.DataSource = CreateTable_2();
            grd_I_List.DataSource = CreateTable_I_Cust();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("sales_name", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("sales_no", typeof(string));
            _tbl.Columns.Add("ship_type", typeof(string));
            _tbl.Columns.Add("sales_type", typeof(string));
            _tbl.Columns.Add("ship_gubun", typeof(string));
            _tbl.Columns.Add("sales_area", typeof(string));
            _tbl.Columns.Add("volume", typeof(string));
            _tbl.Columns.Add("net_revenue", typeof(int));
            _tbl.Columns.Add("search", typeof(string));
            _tbl.Columns.Add("contact", typeof(string));
            _tbl.Columns.Add("quotation", typeof(string));
            _tbl.Columns.Add("need", typeof(string));
            _tbl.Columns.Add("transition", typeof(string));
            _tbl.Columns.Add("arrange", typeof(string));
            _tbl.Columns.Add("repeat", typeof(string));
            _tbl.Columns.Add("fail", typeof(string));
            _tbl.Columns.Add("quotation_date", typeof(string));
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("status", typeof(string));
            _tbl.Columns.Add("dbo_set", typeof(string));

            return _tbl;
        }

        private DataTable CreateTable_1()
        {
            //=====
            _tbl_1.Columns.Add("view_check", typeof(string));
            _tbl_1.Columns.Add("month", typeof(string));
            _tbl_1.Columns.Add("m_date", typeof(string));
            _tbl_1.Columns.Add("sales_name", typeof(string));
            _tbl_1.Columns.Add("cust_name", typeof(string));
            _tbl_1.Columns.Add("cust_pic", typeof(string));
            _tbl_1.Columns.Add("item_name", typeof(string));
            _tbl_1.Columns.Add("m_contents", typeof(string));
            _tbl_1.Columns.Add("cust_id", typeof(string));
            _tbl_1.Columns.Add("dbo_set", typeof(string));
            _tbl_1.Columns.Add("c_cust_chkeck", typeof(string));

            return _tbl_1;
        }

        private DataTable CreateTable_2()
        {
            //=====
            _tbl_2.Columns.Add("sales_name", typeof(string));
            _tbl_2.Columns.Add("r_type", typeof(string));
            _tbl_2.Columns.Add("1m", typeof(string));
            _tbl_2.Columns.Add("2m", typeof(string));
            _tbl_2.Columns.Add("3m", typeof(string));
            _tbl_2.Columns.Add("4m", typeof(string));
            _tbl_2.Columns.Add("5m", typeof(string));
            _tbl_2.Columns.Add("6m", typeof(string));
            _tbl_2.Columns.Add("7m", typeof(string));
            _tbl_2.Columns.Add("8m", typeof(string));
            _tbl_2.Columns.Add("9m", typeof(string));
            _tbl_2.Columns.Add("10m", typeof(string));
            _tbl_2.Columns.Add("11m", typeof(string));
            _tbl_2.Columns.Add("12m", typeof(string));
            _tbl_2.Columns.Add("color_set", typeof(string));

            return _tbl_2;
        }

        private DataTable CreateTable_I_Cust()
        {
            //=====
            _tbl_I_Cust.Columns.Add("cust_id", typeof(string));
            _tbl_I_Cust.Columns.Add("cust_name", typeof(string));
            _tbl_I_Cust.Columns.Add("sales_name", typeof(string));
            _tbl_I_Cust.Columns.Add("m_date", typeof(string));
            _tbl_I_Cust.Columns.Add("m_contents", typeof(string));
            _tbl_I_Cust.Columns.Add("dbo_set", typeof(string));

            return _tbl_I_Cust;
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "net_revenue")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,##0}", double.Parse(sTemp));
            }

            if (e.Column.FieldName == "quotation_date")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "") e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
            }
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK_Data;

            //=====
            if (e.Column.FieldName == "fail")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "fail");
                if (sCHK_Data == "FAIL")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Red;
                }

                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status");
                if (sCHK_Data == "FINISH")
                {
                    //=====
                    e.Appearance.ForeColor = Color.White;
                    e.Appearance.BackColor = Color.Blue;
                }
            }

            if (e.Column.FieldName == "search")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "search");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "contact")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "contact");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "quotation")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "quotation");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "need")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "need");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "transition")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "transition");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "arrange")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "arrange");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }

            if (e.Column.FieldName == "repeat")
            {
                sCHK_Data = grd_List_View.GetRowCellDisplayText(e.RowHandle, "repeat");
                if (sCHK_Data == "OK")
                {
                    e.Appearance.ForeColor = Color.Blue;
                    e.Appearance.BackColor = Color.Blue;
                }
                else
                {
                    e.Appearance.ForeColor = Color.Red;
                    e.Appearance.BackColor = Color.Red;
                }
            }
        }

        private void frmSales_Search_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1260, 772);
        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            string sTemp_Dept = cbo_Dept_1.Text.Trim().Substring(1, 2);

            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";

            dt_1 = f_om_sales.get_Sales_2(sDBO_Set);
            
            
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmSales_Search_Load(object sender, EventArgs e)
        {
            //=====
            tab_Main.SelectedTabPage = tab_Search_1;
            tab_Main.SelectedTabPage = tab_Search_2;
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSearch_Flag = "", sSales_ID, sSales_Name, sCust_ID, sCust_Name, sSales_No, sSales_Method, sales_Type, sResult, sStatus, sTemp_Dept = "", sTemp_Code = "", sUser_ID_List = "";
            string sNet_Revenue;
            int sTotal_Sales_No = 0, sTotal_Net_Rev = 0;

            //=====
            SqlDataReader dr_1;
            SqlDataReader dr_2 = null;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;
            grd_List.Enabled = false;

            //=====
            sTemp_Dept = cbo_Dept_1.Text.Trim().Substring(1, 2);
            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (sTemp_Dept == "72") sDBO_Set = "FLOGIS_CHN.DBO.";
            
            //=====
            txt_Total_Sales_No.Text = "0"; txt_Total_Net_Rev.Text = "0";
            dr_1 = null;

            if (dtm_Date1.Text.Trim() != "" && dtm_Date2.Text.Trim() != "" && cbo_FM_Sales.Text.Trim() == "" && pop_Cust_ID.Text.Trim() == "")
                sSearch_Flag = "Date Search";

            if (dtm_Date1.Text.Trim() != "" && dtm_Date2.Text.Trim() != "" && cbo_FM_Sales.Text.Trim() != "" && pop_Cust_ID.Text.Trim() == "")
                sSearch_Flag = "User Search";

            if (dtm_Date1.Text.Trim() != "" && dtm_Date2.Text.Trim() != "" && cbo_FM_Sales.Text.Trim() == "" && sTemp_Dept != "00" && pop_Cust_ID.Text.Trim() == "")
            {
                sSearch_Flag = "Dept Search";

                if (sTemp_Dept == "00") sTemp_Dept = "'09', '10', '12', '13', '14', '15', '16', '17', '18'";

                if (sDBO_Set == "")
                {
                    dr_2 = f_co_user.Get_USER_2(sTemp_Dept);
                }
                else
                {
                    dr_2 = f_co_user.Get_USER_Foreign(sTemp_Dept, sDBO_Set);
                }

                if (sTemp_Dept == "14" || sTemp_Dept == "99")
                {
                    if (sTemp_Dept == "14") sTemp_Dept = "'09', '10', '12', '14', '15', '16', '17', '18'";
                    if (sTemp_Dept == "99") sTemp_Dept = "'99', '50', '11'";
                    dr_2 = f_co_user.Get_USER_2(sTemp_Dept);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            if (sUser_ID_List == "")
                                sUser_ID_List += "'" + dr_2["USER_ID"].ToString() + "'";
                            else
                                sUser_ID_List += "," + "'" + dr_2["USER_ID"].ToString() + "'";
                        }
                    }
                    dr_2.Close();
                }
                else
                {
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            if (sUser_ID_List == "")
                                sUser_ID_List += "'" + dr_2["USER_ID"].ToString() + "'";
                            else
                                sUser_ID_List += "," + "'" + dr_2["USER_ID"].ToString() + "'";
                        }
                    }
                    dr_2.Close();
                }
            }

            if (dtm_Date1.Text.Trim() == "" && dtm_Date2.Text.Trim() == "" && cbo_FM_Sales.Text.Trim() == "" && pop_Cust_ID.Text.Trim() != "")
                sSearch_Flag = "Cust Search";

            if (dtm_Date1.Text.Trim() != "" && dtm_Date2.Text.Trim() != "" && cbo_FM_Sales.Text.Trim() == "" && pop_Cust_ID.Text.Trim() != "")
                sSearch_Flag = "Date Cust Search";

            //=====
            if (sSearch_Flag == "Date Search") dr_1 = f_om_sales_detail.get_Sales_Detail_1(dtm_Date1.Text.Trim().Replace("-", ""), dtm_Date2.Text.Trim().Replace("-", ""), "", sDBO_Set);
            if (sSearch_Flag == "User Search") dr_1 = f_om_sales_detail.get_Sales_Detail_1(dtm_Date1.Text.Trim().Replace("-", ""), dtm_Date2.Text.Trim().Replace("-", ""), "'" + cbo_FM_Sales.Text.Trim().Split(' ')[0].Replace("[", "").Replace("]","") + "'", sDBO_Set);
            if (sSearch_Flag == "Dept Search") dr_1 = f_om_sales_detail.get_Sales_Detail_1(dtm_Date1.Text.Trim().Replace("-", ""), dtm_Date2.Text.Trim().Replace("-", ""), sUser_ID_List, sDBO_Set);
            if (sSearch_Flag == "Cust Search") dr_1 = f_om_sales_detail.get_Sales_Detail(pop_Cust_ID.Text.Trim(), "", "", sDBO_Set);
            if (sSearch_Flag == "Date Cust Search") dr_1 = f_om_sales_detail.get_Sales_Detail_2(dtm_Date1.Text.Trim().Replace("-", ""), dtm_Date2.Text.Trim().Replace("-", ""), pop_Cust_ID.Text.Trim(), sDBO_Set);

            if (dr_1 == null)
            {
                XtraMessageBox.Show("조회 조건이 충분치 않습니다   다시 확인 바랍니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cbo_FM_Sales.Focus();
                return;
            }

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    
                    sStatus = "PENDING";

                    sCust_ID = dr_1["CUST_ID"].ToString().Trim();

                    sSales_Name = "";
                    sCust_Name = "";

                    dr_2 = f_om_sales.get_Sales(sCust_ID, sDBO_Set);
                    

                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["INFO_CHECK"].ToString().Trim() == "Y")
                        {
                            if (Common.comVarUser_Info_Check != "Y")
                            {
                                if (Common.comVarUserID != dr_2["W_ID"].ToString().Trim())
                                {
                                    continue;
                                }
                            }
                        }

                        sTemp_Code = dr_2["TEMP_CODE"].ToString();
                        if (sTemp_Code == "Y")
                            sTemp_Code = "[T] ";
                        else
                            sTemp_Code = "";

                        sSales_Name = dr_2["SALES_NAME"].ToString();
                        sCust_Name = sTemp_Code + dr_2["CUST_NAME"].ToString();
                    }
                    dr_2.Close();

                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    sSales_ID = dr_1["SALES_ID"].ToString().Trim();
                    sSales_No = dr_1["SALES_NO"].ToString().Trim();
                    sSales_Method = dr_1["SHIP_TYPE"].ToString().Trim();
                    sales_Type = dr_1["SALES_TYPE"].ToString().Trim();

                    //=====
                    grd_List_View.SetRowCellValue(iRowHandle, "sales_name", sSales_Name);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", sCust_Name);
                    grd_List_View.SetRowCellValue(iRowHandle, "sales_no", sSales_No);

                    switch (sSales_Method)
                    {
                        case "OE": { sSales_Method = "Ocean Export"; break; }
                        case "OI": { sSales_Method = "Ocean Import"; break; }
                        case "AE": { sSales_Method = "Air Export"; break; }
                        case "AI": { sSales_Method = "Air Import"; break; }
                        case "NN": { sSales_Method = "NONE"; break; }
                        case "TT": { sSales_Method = "Triangle"; break; }
                    }
                    grd_List_View.SetRowCellValue(iRowHandle, "ship_type", sSales_Method);


                    switch (sales_Type)
                    {
                        case "O": { sales_Type = "NOMI"; break; }
                        case "S": { sales_Type = "SALES"; break; }
                        case "F": { sales_Type = "FREE"; break; }
                        case "L": { sales_Type = "LEAD"; break; }
                        case "N": { sales_Type = "NONE"; break; }
                    }
                    grd_List_View.SetRowCellValue(iRowHandle, "sales_type", sales_Type);

                    grd_List_View.SetRowCellValue(iRowHandle, "ship_gubun", dr_1["SHIP_GUBUN"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "sales_area", dr_1["SALES_AREA"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "volume", dr_1["VOLUME"].ToString().Trim());

                    if (dr_1["NET_REVENUE"].ToString().Trim() == "")
                        sNet_Revenue = "0";
                    else
                        sNet_Revenue = dr_1["NET_REVENUE"].ToString().Trim();

                    grd_List_View.SetRowCellValue(iRowHandle, "net_revenue", sNet_Revenue);

                    grd_List_View.SetRowCellValue(iRowHandle, "quotation_date", dr_1["QUOTATION_DATE"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_id", dr_1["CUST_ID"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "status", sStatus);
                    grd_List_View.SetRowCellValue(iRowHandle, "dbo_set", sDBO_Set);

                    sResult = frmSales_Input.get_Process_Search(sCust_ID, sDBO_Set);

                    if (sResult == "OK")
                        grd_List_View.SetRowCellValue(iRowHandle, "search", "OK");
                    else
                        grd_List_View.SetRowCellValue(iRowHandle, "search", "");

                    sResult = frmSales_Input.get_Process_Contact(sCust_ID, sDBO_Set);
                    

                    if (sResult == "OK")
                        grd_List_View.SetRowCellValue(iRowHandle, "contact", "OK");
                    else
                        grd_List_View.SetRowCellValue(iRowHandle, "contact", "");

                    sResult = frmSales_Input.get_Process_Arrange_Repeat(sSales_No, sDBO_Set);
                    

                    if (Int32.Parse(sResult) > 0)
                    {
                        if (Int32.Parse(sResult) == 1)
                            grd_List_View.SetRowCellValue(iRowHandle, "arrange", "OK");
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "arrange", "");

                        if (Int32.Parse(sResult) > 1)
                        {
                            grd_List_View.SetRowCellValue(iRowHandle, "arrange", "OK");
                            grd_List_View.SetRowCellValue(iRowHandle, "repeat", "OK");
                            grd_List_View.SetRowCellValue(iRowHandle, "status", "SUCCESS");
                        }
                    }
                    else
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "arrange", "");
                        grd_List_View.SetRowCellValue(iRowHandle, "repeat", "");
                    }

                    dr_2 = f_om_sales_detail.get_Sales_Detail(sCust_ID, sSales_No, sDBO_Set);

                    if (dr_2.HasRows)
                    {
                        dr_2.Read();

                        if (dr_2["QUOTATION"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "quotation", "OK");
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "quotation", "");

                        if (dr_2["NEED"].ToString() != "")
                            grd_List_View.SetRowCellValue(iRowHandle, "need", "OK");
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "need", "");

                        if (dr_2["TRANSITION"].ToString() == "Y")
                            grd_List_View.SetRowCellValue(iRowHandle, "transition", "OK");
                        else
                            grd_List_View.SetRowCellValue(iRowHandle, "transition", "");

                        if (dr_2["FINISH"].ToString() == "Y")
                        {
                            grd_List_View.SetRowCellValue(iRowHandle, "fail", "FINISH");
                            grd_List_View.SetRowCellValue(iRowHandle, "status", "FINISH");
                        }

                        if (dr_2["FAIL"].ToString() != "")
                        {
                            grd_List_View.SetRowCellValue(iRowHandle, "search", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "contact", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "quotation", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "need", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "transition", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "arrange", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "repeat", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "fail", "FAIL");
                            grd_List_View.SetRowCellValue(iRowHandle, "status", "FAIL");
                        }
                    }
                    dr_2.Close();

                    Application.DoEvents();
                }
            }
            dr_1.Close();

            grd_List_View.RefreshData();

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (cbo_Sarch_Condition.Text != "ALL")
            {
                display_Row_Condition(cbo_Sarch_Condition.Text);
                grd_List_View.RefreshData();
            }
            grd_List_View.FocusedRowHandle = -1;


            for (int i = 0; i < grd_List_View.RowCount; i++)
            {
                sTotal_Sales_No++;
                sNet_Revenue = grd_List_View.GetRowCellValue(grd_List_View.GetRowHandle(i), "net_revenue").ToString().Trim();

                if (sNet_Revenue == "") sNet_Revenue = "0";
                sTotal_Net_Rev = sTotal_Net_Rev + Convert.ToInt32(sNet_Revenue);
            }

            txt_Total_Sales_No.Text = string.Format("{0:#,##0}", double.Parse(sTotal_Sales_No.ToString()));
            txt_Total_Net_Rev.Text = string.Format("{0:#,##0}", double.Parse(sTotal_Net_Rev.ToString()));

            //=====
            grd_List.Enabled = true;

            //=====
            if (chk_ALL_Tab_View.Checked == true)
            {
                //=====
                tab_Main.SelectedTabPage = tab_Search_1;
                cbo_FM_Sales_2.Text = ""; pop_Cust_S_ID.Text = ""; txt_Cust_S_Name.Text = "";
                dtm_S_Date1.Text = dtm_Date1.Text;
                dtm_S_Date2.Text = dtm_Date2.Text;
                cbo_Dept_2.Text = cbo_Dept_1.Text;
                cmd_S_Search_Click(null, null);
                Application.DoEvents();

                tab_Main.SelectedTabPage = tab_Search_4;
                cmd_I_Search_Click(null, null);

                //tab_Main.SelectedTabPage = tab_Search_3;
                //txt_Year.Text = dtm_Date1.Text.Substring(0, 4);
                //cbo_Dept.Text = cbo_Dept_1.Text;
                //cmd_D_Search_Click(null, null);

                tab_Main.SelectedTabPage = tab_Search_2;
                Application.DoEvents();
            }

            //=====
            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Row_Condition(string sArg_Flag)
        {
            //=====
            int iRowHandle;
            string sTemp;

            //=====
            for (int i = grd_List_View.DataRowCount - 1; i >= 0; i--)
            {
                //=====
                iRowHandle = grd_List_View.GetRowHandle(i);
                sTemp = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString().Trim();

                if (sTemp != sArg_Flag) grd_List_View.DeleteRow(iRowHandle);

            }
            grd_List_View.RefreshData();
        }

        private void display_Row_Condition_VNM(string sArg_Flag)
        {
            //=====
            int iRowHandle;
            string sTemp;

            //=====
            for (int i = grd_List_View.DataRowCount - 1; i >= 0; i--)
            {
                //=====
                iRowHandle = grd_List_View.GetRowHandle(i);
                sTemp = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString().Trim();

                if (sTemp != sArg_Flag) grd_List_View.DeleteRow(iRowHandle);

            }
            grd_List_View.RefreshData();
        }

        public void cmd_S_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSearch_Flag = "", sMonth, sM_Date, sSales_ID_List, sTemp_Dept = "", sSales_ID, sUser_Name, sInter_Cust;

            //=====
            SqlDataReader dr_view;

            //=====
            sTemp_Dept = cbo_Dept_2.Text.Trim().Substring(1, 2);
            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (sTemp_Dept == "72") sDBO_Set = "FLOGIS_CHN.DBO.";

            if (cbo_FM_Sales_2.Text.Trim() == "")
            {
                sSales_ID = "";
            }
            else
            {
                sSales_ID = cbo_FM_Sales_2.Text.Trim().Split(' ')[0].Replace("[", "").Replace("]","");
            }

            //=====
            if (dtm_S_Date1.Text.Trim() == "" && dtm_S_Date2.Text.Trim() == "" && sSales_ID == "" && pop_Cust_S_ID.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory clause...[ Meeting Date ]...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_S_Date1.Focus();
                return;
            }

            //=====
            if ((dtm_S_Date1.Text.Trim() == "" || dtm_S_Date2.Text.Trim() == "") && sSales_ID != "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory clause...[ Meeting Date ]...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_S_Date1.Focus();
                return;
            }

            //=====
            if ((dtm_S_Date1.Text.Trim() != "" && dtm_S_Date2.Text.Trim() != "") && sSales_ID != "") sSearch_Flag = "User Search";
            if ((dtm_S_Date1.Text.Trim() != "" && dtm_S_Date2.Text.Trim() != "") && sSales_ID == "") sSearch_Flag = "Date Search";
            if ((dtm_S_Date1.Text.Trim() == "" && dtm_S_Date2.Text.Trim() == "" && sSales_ID == "") && pop_Cust_S_ID.Text.Trim() != "") sSearch_Flag = "Customer Search";

            if (sSearch_Flag == "")
            {
                XtraMessageBox.Show("검색 조건 오류 입니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                dtm_S_Date1.Focus();
                return;
            }

            //=====
            SqlDataReader dr_1, dr_2;
            Cursor.Current = Cursors.WaitCursor;

            //=====
            dr_1 = null;
            sSales_ID_List = "";
            sTemp_Dept = cbo_Dept_2.Text.Trim().Substring(1, 2);

            if (cbo_Dept_2.Text != "" && sSearch_Flag != "User Search" && sSearch_Flag != "Customer Search")
            {
                if (sTemp_Dept == "00") sTemp_Dept = "'09', '10', '12', '13', '14', '15', '16', '17', '18'";

                //=====
                if (sDBO_Set == "")
                {
                    dr_2 = f_co_user.Get_USER_2(sTemp_Dept);
                }
                else
                {
                    dr_2 = f_co_user.Get_USER_Foreign(sTemp_Dept, sDBO_Set);
                }

                if (sTemp_Dept == "14" || sTemp_Dept == "99")
                {
                    if (sTemp_Dept == "14") sTemp_Dept = "'09', '10', '12', '14', '15', '16', '17', '18'";
                    if (sTemp_Dept == "99") sTemp_Dept = "'99', '11', '50'";
                    dr_2 = f_co_user.Get_USER_2(sTemp_Dept);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            if (sSales_ID_List == "")
                                sSales_ID_List += "'" + dr_2["USER_ID"].ToString() + "'";
                            else
                                sSales_ID_List += "," + "'" + dr_2["USER_ID"].ToString() + "'";
                        }
                    }
                    dr_2.Close();
                }
                else
                {
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            if (sSales_ID_List == "")
                                sSales_ID_List += "'" + dr_2["USER_ID"].ToString() + "'";
                            else
                                sSales_ID_List += "," + "'" + dr_2["USER_ID"].ToString() + "'";
                        }
                    }
                    dr_2.Close();
                }
            }
            else
            {
                //=====
                if (sSales_ID != "")
                    sSales_ID_List = "'" + sSales_ID + "'";

            }

            //=====
            _tbl_1.Clear();
            grd_S_List.DataSource = null; Application.DoEvents();
            grd_S_List.DataSource = _tbl_1; Application.DoEvents();
            grd_S_List.Enabled = false;

            //=====
            dr_1 = null;

            if (sSearch_Flag == "Date Search") dr_1 = f_om_sales_meeting.get_Sales_Meeting_1(dtm_S_Date1.Text.Trim().Replace("-", ""), dtm_S_Date2.Text.Trim().Replace("-", ""), sSales_ID_List, sDBO_Set);
            if (sSearch_Flag == "User Search") dr_1 = f_om_sales_meeting.get_Sales_Meeting_1(dtm_S_Date1.Text.Trim().Replace("-", ""), dtm_S_Date2.Text.Trim().Replace("-", ""), sSales_ID_List, sDBO_Set);
            if (sSearch_Flag == "Customer Search") dr_1 = f_om_sales_meeting.get_Sales_Meeting_1(pop_Cust_S_ID.Text.Trim(), sDBO_Set);

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    if (dr_1["INFO_CHECK"].ToString().Trim() == "Y")
                    {
                        if (Common.comVarUser_Info_Check != "Y")
                        {
                            if (Common.comVarUserID != dr_1["W_ID"].ToString().Trim())
                            {
                                continue;
                            }
                        }
                    }

                    sUser_Name = f_co_user.Get_USER_K_Name(dr_1["SALES_ID"].ToString());
                    
                    //=====
                    grd_S_List_View.AddNewRow();
                    iRowHandle = grd_S_List_View.GetRowHandle(grd_S_List_View.DataRowCount);

                    sM_Date = dr_1["M_DATE"].ToString();
                    sMonth = Int32.Parse(sM_Date.Substring(4, 2)).ToString() + "월";
                    sM_Date = Common.convert_8_DateTime(sM_Date);

                    grd_S_List_View.SetRowCellValue(iRowHandle, "month", sMonth);
                    grd_S_List_View.SetRowCellValue(iRowHandle, "m_date", sM_Date);
                    grd_S_List_View.SetRowCellValue(iRowHandle, "sales_name", sUser_Name);

                    grd_S_List_View.SetRowCellValue(iRowHandle, "cust_name", dr_1["CUST_NAME"].ToString());
                    grd_S_List_View.SetRowCellValue(iRowHandle, "cust_pic", dr_1["CUST_PIC"].ToString());
                    grd_S_List_View.SetRowCellValue(iRowHandle, "item_name", dr_1["ITEM_NAME"].ToString());

                    grd_S_List_View.SetRowCellValue(iRowHandle, "m_contents", dr_1["M_CONTENTS"].ToString());

                    grd_S_List_View.SetRowCellValue(iRowHandle, "cust_id", dr_1["CUST_ID"].ToString());
                    grd_S_List_View.SetRowCellValue(iRowHandle, "dbo_set", sDBO_Set);

                    dr_view = f_om_sales_meeting.get_View_Check(dr_1["CUST_ID"].ToString(), dr_1["M_DATE"].ToString(), Common.comVarUserID, sDBO_Set);

                    if (dr_view.HasRows)
                    {
                        grd_S_List_View.SetRowCellValue(iRowHandle, "view_check", "Y");
                    }
                    else
                    {
                        grd_S_List_View.SetRowCellValue(iRowHandle, "view_check", "");
                    }

                    grd_S_List_View.SetRowCellValue(iRowHandle, "c_cust_chkeck", dr_1["INTER_CUSTOMER"].ToString());

                    Application.DoEvents();

                    dr_view.Close();
                }
            }
            dr_1.Close();
            grd_S_List_View.RefreshData();
            grd_S_List_View.FocusedRowHandle = -1;

            //=====
            grd_S_List.Enabled = true;

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_D_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSales_ID, sSales_Name, sDept, sCHK = "0", sColor_Set, sUser_ID_List = "", sTemp_Dept = "";

            //=====
            SqlDataReader dr_1, dr_2;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            _tbl_2.Clear();
            grd_D_List.DataSource = null; Application.DoEvents();
            grd_D_List.DataSource = _tbl_2; Application.DoEvents();

            //=====
            dr_1 = null; dr_2 = null;

            sDBO_Set = "";

            sDept = cbo_Dept.Text.Substring(1, 2);

            if (sDept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sDept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (sDept == "72") sDBO_Set = "FLOGIS_CHN.DBO.";

            if (sDept == "00") sDept = "'09', '10', '12', '13', '14', '15', '16', '17', '18'";

            if (sDept == "70" || sDept == "71" || sDept == "72")
            {
                dr_1 = f_co_user.Get_USER_Foreign(sDept, sDBO_Set);
            }
            else
            {
                dr_1 = f_co_user.Get_USER_2(sDept);
            }

            if (sDept == "14" || sDept == "99")
            {
                //=====
                if (sDept == "14") sTemp_Dept = "'09', '10', '12', '14', '15', '16', '17', '18'";
                if (sDept == "99") sTemp_Dept = "'99', '11', '50'";
                dr_2 = f_co_user.Get_USER_2(sTemp_Dept);
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        if (sUser_ID_List == "")
                            sUser_ID_List += "'" + dr_2["USER_ID"].ToString() + "'";
                        else
                            sUser_ID_List += "," + "'" + dr_2["USER_ID"].ToString() + "'";
                    }
                }
                dr_2.Close();
                sUser_ID_List = sUser_ID_List.Replace("'", "");
                
                for (int i = 0; i < sUser_ID_List.Split(new char[] { ',' }).Length; i++)
                {
                    dr_1 = f_co_user.get_USER(sUser_ID_List.Split(new char[] { ',' })[i]);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        //=====
                        sSales_ID = dr_1["USER_ID"].ToString();
                        sSales_Name = dr_1["USER_KNAME"].ToString();

                        if (sCHK == "0")
                        {
                            sColor_Set = "0";
                            sCHK = "1";
                        }
                        else
                        {
                            sColor_Set = "1";
                            sCHK = "0";
                        }

                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Sales Call", sColor_Set);
                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Sales Lead", sColor_Set);
                        //display_Dashboard_Detail(sSales_ID, sSales_Name, "Net Revenue", sColor_Set);
                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Quotation", sColor_Set);
                        display_Dashboard_Detail_1(sSales_ID, sSales_Name, "New Business", sColor_Set);
                    }
                    dr_1.Close();
                }
            }
            else
            {
                if (dr_1.HasRows)
                {
                    //=====
                    while (dr_1.Read())
                    {
                        //=====
                        sSales_ID = dr_1["USER_ID"].ToString();
                        sSales_Name = dr_1["USER_KNAME"].ToString();

                        if (sCHK == "0")
                        {
                            sColor_Set = "0";
                            sCHK = "1";
                        }
                        else
                        {
                            sColor_Set = "1";
                            sCHK = "0";
                        }

                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Sales Call", sColor_Set);
                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Sales Lead", sColor_Set);
                        //display_Dashboard_Detail(sSales_ID, sSales_Name, "Net Revenue", sColor_Set);
                        display_Dashboard_Detail(sSales_ID, sSales_Name, "Quotation", sColor_Set);
                        display_Dashboard_Detail_1(sSales_ID, sSales_Name, "New Business", sColor_Set);
                    }
                }
                dr_1.Close();
            }

            //=====
            //grd_D_List_View.Columns["sales_name"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;
            grd_D_List_View.RefreshData();
            //grd_D_List_View.FocusedRowHandle = -1;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Dashboard_Detail(string sArg_Sales_ID, string sArg_Sales_Name, string sArg_Title, string sArg_Color_Set)
        {
            //=====
            int iRowHandle;
            string sMonth, sTemp_Count = "", sYYYYMM;

            //=====
            SqlDataReader dr_2 = null;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            grd_D_List_View.AddNewRow();
            iRowHandle = grd_D_List_View.GetRowHandle(grd_D_List_View.DataRowCount);
            for (int i = 1; i <= 12; i++)
            {
                //=====
                sMonth = i.ToString("00");
                sYYYYMM = txt_Year.Text + sMonth;

                if (Int32.Parse(Common.comVarUserDate.Substring(0, 6)) >= Int32.Parse(sYYYYMM))
                {
                    grd_D_List_View.SetRowCellValue(iRowHandle, "sales_name", sArg_Sales_Name);
                    grd_D_List_View.SetRowCellValue(iRowHandle, "r_type", sArg_Title);

                    if (sArg_Title == "Sales Call") dr_2 = f_om_sales_meeting.get_Sales_Meeting_Count(sYYYYMM, sArg_Sales_ID, sDBO_Set);
                    if (sArg_Title == "Sales Lead") dr_2 = f_om_sales_detail.get_Sales_Detail_Count(sYYYYMM, sArg_Sales_ID, sArg_Title, sDBO_Set);
                    if (sArg_Title == "Net Revenue") dr_2 = f_om_sales_detail.get_Sales_Detail_Nevenue_SUM(sYYYYMM, sArg_Sales_ID, sDBO_Set);
                    if (sArg_Title == "Quotation") dr_2 = f_om_sales_detail.get_Sales_Detail_Count(sYYYYMM, sArg_Sales_ID, sArg_Title, sDBO_Set);

                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        sTemp_Count = dr_2[0].ToString();
                        if (sTemp_Count == "0") sTemp_Count = "";
                    }
                    dr_2.Close();
                    grd_D_List_View.SetRowCellValue(iRowHandle, grd_D_List_View.Columns[i + 1], sTemp_Count);
                }
            }

            grd_D_List_View.SetRowCellValue(iRowHandle, "color_set", sArg_Color_Set);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Dashboard_Detail_1(string sArg_Sales_ID, string sArg_Sales_Name, string sArg_Title, string sArg_Color_Set)
        {
            //=====
            int iRowHandle;
            int iSales_No_Count = 0;
            string sMonth, sYYYYMM, sSales_No, sSales_No_All_Count, sTemp;

            //=====
            SqlDataReader dr_2, dr_3 = null, dr_4 = null ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            grd_D_List_View.AddNewRow();
            iRowHandle = grd_D_List_View.GetRowHandle(grd_D_List_View.DataRowCount);
            for (int i = 1; i <= 12; i++)
            {
                //=====
                sMonth = i.ToString("00");
                sYYYYMM = txt_Year.Text + sMonth;
                iSales_No_Count = 0;

                if (Int32.Parse(Common.comVarUserDate.Substring(0, 6)) >= Int32.Parse(sYYYYMM))
                {
                    grd_D_List_View.SetRowCellValue(iRowHandle, "sales_name", sArg_Sales_Name);
                    grd_D_List_View.SetRowCellValue(iRowHandle, "r_type", sArg_Title);

                    dr_2 = f_om_sales_detail.get_Sales_Detail_Transition(sArg_Sales_ID, sDBO_Set);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //=====
                            sSales_No = dr_2["SALES_NO"].ToString();

                            if (sDBO_Set=="") dr_4 = f_om_booking.get_Booking_SalesNo_Count(sSales_No, "");
                            if (sDBO_Set != "") dr_4 = f_om_booking.get_Booking_SalesNo_Count_Foreign(sSales_No, "", sDBO_Set);

                            dr_4.Read();
                            sSales_No_All_Count = dr_4["CNT"].ToString();
                            dr_4.Close();

                            if (Int32.Parse(sSales_No_All_Count) == 1)
                            {
                                //=====
                                if (sDBO_Set == "") dr_3 = f_om_booking.get_Booking_SalesNo_Count(sSales_No, sYYYYMM);
                                if (sDBO_Set != "") dr_3 = f_om_booking.get_Booking_SalesNo_Count_Foreign(sSales_No, sYYYYMM, sDBO_Set);
                                if (dr_3.HasRows)
                                {
                                    dr_3.Read();
                                    sTemp = dr_3["CNT"].ToString();
                                    iSales_No_Count = iSales_No_Count + Int32.Parse(sTemp);
                                }
                                dr_3.Close();
                            }
                        }
                    }
                    dr_2.Close();

                    if (iSales_No_Count != 0)
                        grd_D_List_View.SetRowCellValue(iRowHandle, grd_D_List_View.Columns[i + 1], iSales_No_Count.ToString());

                }
            }

            grd_D_List_View.SetRowCellValue(iRowHandle, "color_set", sArg_Color_Set);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            cbo_FM_Sales.Text = "";

            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            string sTemp_Dept = cbo_Dept_1.Text.Trim().Substring(1, 2);

            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                return;
            }

            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";

            cbo_FM_Sales.Text = "";

            //===== 일반 Code 가져 올 경우
            dr_1 = f_om_sales.get_Sales(pop_Cust_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Cust_Name.Text = dr_1["CUST_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
            }
            dr_1.Close();

            //dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
            //if (dt_1.Rows.Count > 0)
            //{
            //    //=====
            //    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
            //}
            //else
            //{
            //    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    pop_Cust_ID.Text = "";
            //    txt_Cust_Name.Text = "";
            //}
            //dt_1.Dispose();   
        }

        

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ CUSTOMER 1 CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ SALES 1 USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ VNM CUSTOMER CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ VNM CUSTOMER 1 CODE ]": { search_Code_Grid_View("CUST_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ VNM SALES USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }
                    case "[ VNM SALES 1 USER CODE ]": { search_Code_Grid_View("USER_KNAME LIKE", txt_DESC.Text.Trim()); break; }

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
                case "[ CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ CUSTOMER 1 CODE ]": { pop_Cust_S_ID.Text = sCode; break; }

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
            pop_Cust_S_ID.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCUST_ID = null, sDBO_Loc = null ;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int iRowHandle = grd_List_View.FocusedRowHandle;
            if (iRowHandle >= 0)
            {
                //=====
                sCUST_ID = grd_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString();

                //===== Multi Window
                if (frmSales_Input_old == null) frmSales_Input_old = new frmSales_Input_old();
                if (frmSales_Input_old.IsDisposed == true) frmSales_Input_old = new frmSales_Input_old();

                if (Properties.Settings.Default.Multi_Window != "Y")
                {
                    if (Common.formIsExist(frmSales_Input_old.GetType(), frmMain._Main_Frm))
                    {
                        frmSales_Input_old = new frmSales_Input_old();
                        frmSales_Input_old.MdiParent = this.MdiParent;

                        if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                            frmSales_Input_old.chk_Temp.Checked = true;
                        else
                            frmSales_Input_old.chk_Temp.Checked = false;

                        frmSales_Input_old.pop_Cust_ID.Text = sCUST_ID;
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                        frmSales_Input_old.cbo_Gubun_DBO.Text = sDBO_Loc;

                        frmSales_Input_old.cmd_Search_Click(null, null);
                        frmSales_Input_old.Show();
                    }
                    else
                    {
                        frmSales_Input_old.MdiParent = this.MdiParent;

                        if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                            frmSales_Input_old.chk_Temp.Checked = true;
                        else
                            frmSales_Input_old.chk_Temp.Checked = false;

                        frmSales_Input_old.pop_Cust_ID.Text = sCUST_ID;
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                        if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                        frmSales_Input_old.cbo_Gubun_DBO.Text = sDBO_Loc;

                        frmSales_Input_old.cmd_Search_Click(null, null);
                        frmSales_Input_old.Show();
                    }
                }
                else
                {
                    frmSales_Input_old frm = new frmSales_Input_old();
                    frm.MdiParent = this.MdiParent;

                    if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                        frm.chk_Temp.Checked = true;
                    else
                        frm.chk_Temp.Checked = false;

                    frm.pop_Cust_ID.Text = sCUST_ID;
                    if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                    if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                    if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                    if (grd_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                    frm.cbo_Gubun_DBO.Text = sDBO_Loc;

                    frm.cmd_Search_Click(null, null);
                    frm.Show();
                }
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void frmSales_Search_Shown(object sender, EventArgs e)
        {
            //=====
            txt_Year.Text = Common.comVarUserDate.Substring(0, 4);

            cbo_FM_Sales.Text = "[" + Common.comVarUserID + "]" + " " + Common.comVarUser_K_Name;
            cbo_FM_Sales_2.Text = "[" + Common.comVarUserID + "]" + " " + Common.comVarUser_K_Name;
            cbo_Dept_1_Leave(null, null);
            cbo_Dept_2_Leave(null, null);

            tab_Main.SelectedTabPage = tab_Search_2;
            dtm_Date1.Focus();

        }

        private void cmd_S_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void pop_Cust_S_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_S_ID.Properties.PopupControl = pop_Help1;

            dtm_S_Date1.Text = ""; dtm_S_Date2.Text = "";
            cbo_FM_Sales_2.Text = "";

        }

        private void pop_Cust_S_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_S_ID.Text == "")
            {
                txt_Cust_S_Name.Text = "";
                return;
            }

            cbo_FM_Sales_2.Text = ""; 

            //===== 일반 Code 가져 올 경우
            dr_1 = f_om_sales.get_Sales(pop_Cust_S_ID.Text.Trim(), sDBO_Set);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Cust_S_Name.Text = dr_1["CUST_NAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_S_ID.Text = "";
                txt_Cust_S_Name.Text = "";
            }
            dr_1.Close();

            ////===== 일반 Code 가져 올 경우
            //dt_1 = f_co_customer.get_Customer(pop_Cust_S_ID.Text.Trim());
            //if (dt_1.Rows.Count > 0)
            //{
            //    //=====
            //    txt_Cust_S_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
            //}
            //else
            //{
            //    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    pop_Cust_S_ID.Text = "";
            //    txt_Cust_S_Name.Text = "";
            //}
            //dt_1.Dispose();   
        }

        private void pop_CUST_S_ID_Properties_Popup(object sender, EventArgs e)
        {
            string sTemp_Dept = cbo_Dept_2.Text.Trim().Substring(1, 2);

            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";

            dt_1 = f_om_sales.get_Sales_2(sDBO_Set);
            
            
            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Cust_S_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_S_Search.Focus();
        }

        private void tab_Main_SelectedPageChanged(object sender, DevExpress.XtraTab.TabPageChangedEventArgs e)
        {
            //dtm_Date1.Text = DateTime.Today.AddDays(-15).ToString("yyyy-MM-dd");
            //dtm_Date2.Text = DateTime.Today.AddDays(15).ToString("yyyy-MM-dd");

            //=====
            switch (tab_Main.SelectedTabPage.Text.Trim())
            {
                case "[ Sales Pipeline Search ]":
                    dtm_Date1.Focus();
                    if (dtm_Date1.Text == "") dtm_Date1.Text = DateTime.Today.AddDays(-15).ToString("yyyy-MM-dd");
                    if (dtm_Date2.Text == "") dtm_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    break;

                case "[ Sales Call Search ]":
                    dtm_S_Date1.Focus();
                    if (dtm_S_Date1.Text == "") dtm_S_Date1.Text = DateTime.Today.AddDays(-15).ToString("yyyy-MM-dd");
                    if (dtm_S_Date2.Text == "") dtm_S_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    break;

                case "[ Dashboard Manager ]":
                    txt_Year.Focus();
                    break;

                case "[ Interest Customer ]":
                    if (dtm_I_Date1.Text == "") dtm_I_Date1.Text = DateTime.Today.AddDays(-30).ToString("yyyy-MM-dd");
                    if (dtm_I_Date2.Text == "") dtm_I_Date2.Text = Common.convert_8_DateTime(Common.comVarUserDate);
                    break;

                default:
                    break;
            }
        }

        private void grd_S_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle, iColumn;
            string sCUST_ID, sCUST_Name, sMeeting_Contents, sDBO_Loc = null ;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            iColumn = grd_S_List_View.FocusedColumn.ColumnHandle;
            iRowHandle = grd_S_List_View.FocusedRowHandle;

            if (iColumn < 6)
            {
                //=====
                if (iRowHandle >= 0)
                {
                    //=====
                    sCUST_ID = grd_S_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString();

                    //===== Multi Window
                    if (frmSales_Input_old == null) frmSales_Input_old = new frmSales_Input_old();
                    if (frmSales_Input_old.IsDisposed == true) frmSales_Input_old = new frmSales_Input_old();

                    if (Properties.Settings.Default.Multi_Window != "Y")
                    {
                        if (Common.formIsExist(frmSales_Input_old.GetType(), frmMain._Main_Frm))
                        {
                            frmSales_Input_old = new frmSales_Input_old();
                            frmSales_Input_old.MdiParent = this.MdiParent;
                            frmSales_Input_old.Show();

                            if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                                frmSales_Input_old.chk_Temp.Checked = true;
                            else
                                frmSales_Input_old.chk_Temp.Checked = false;

                            frmSales_Input_old.pop_Cust_ID.Text = sCUST_ID;
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                            frmSales_Input_old.cbo_Gubun_DBO.Text = sDBO_Loc;

                            frmSales_Input_old.cmd_Search_Click(null, null);
                        }
                        else
                        {
                            frmSales_Input_old.MdiParent = this.MdiParent;
                            frmSales_Input_old.Show();

                            if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                                frmSales_Input_old.chk_Temp.Checked = true;
                            else
                                frmSales_Input_old.chk_Temp.Checked = false;

                            frmSales_Input_old.pop_Cust_ID.Text = sCUST_ID;
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                            if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                            frmSales_Input_old.cbo_Gubun_DBO.Text = sDBO_Loc;

                            frmSales_Input_old.cmd_Search_Click(null, null);
                        }
                    }
                    else
                    {
                        frmSales_Input_old frm = new frmSales_Input_old();
                        frm.MdiParent = this.MdiParent;
                        frm.Show();

                        if (sCUST_ID.Substring(0, 2) == "T1" || sCUST_ID.Substring(0, 2) == "T2")
                            frm.chk_Temp.Checked = true;
                        else
                            frm.chk_Temp.Checked = false;

                        frm.pop_Cust_ID.Text = sCUST_ID;
                        if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                        if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                        if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                        if (grd_S_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";
                        frm.cbo_Gubun_DBO.Text = sDBO_Loc;

                        frm.cmd_Search_Click(null, null);
                    }
                }
            }
            else
            {
                //=====
                mom_Meet_Contents.Text = "";
                lbl_Cust_Name.Text = "";
                sMeeting_Contents = grd_S_List_View.GetRowCellValue(iRowHandle, "m_contents").ToString();
                sCUST_Name = grd_S_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString();

                //mom_Meet_Contents.Location = new Point(539, 377);
                pnl_Meeting_Contents.Visible = true;
                lbl_Cust_Name.Text = sCUST_Name;
                mom_Meet_Contents.Text = sMeeting_Contents;
                mom_Meet_Contents.Focus();

                grd_S_List_View.SetRowCellValue(iRowHandle, "view_check", "Y");
                grd_S_List_View.RowCellStyle += new RowCellStyleEventHandler(grd_S_List_View_RowCellStyle);

                f_om_sales_meeting.update_Sales_Meeting_View_Check(grd_S_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString().Trim(), grd_S_List_View.GetRowCellValue(iRowHandle, "m_date").ToString().Replace("-", ""), Common.comVarUserID, sDBO_Set);
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_D_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void grd_D_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "1m" || e.Column.FieldName == "2m" || e.Column.FieldName == "3m" || e.Column.FieldName == "4m" || e.Column.FieldName == "4m" ||
                e.Column.FieldName == "6m" || e.Column.FieldName == "7m" || e.Column.FieldName == "8m" || e.Column.FieldName == "9m" || e.Column.FieldName == "10m" ||
                e.Column.FieldName == "11m" || e.Column.FieldName == "12m")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,##0}", double.Parse(sTemp));
            }
        }

        private void grd_D_List_View_RowStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowStyleEventArgs e)
        {
            //=====
            string sSales_Type = "";

            //=====
            GridView View = sender as GridView;

            //=====
            if (e.RowHandle >= 0)
            {
                sSales_Type = View.GetRowCellDisplayText(e.RowHandle, "r_type");

                if (sSales_Type == "Sales Call") e.Appearance.ForeColor = Color.DarkViolet;
                if (sSales_Type == "Sales Lead") e.Appearance.ForeColor = Color.DarkOrange;
                //if (sSales_Type == "Net Revenue") e.Appearance.ForeColor = Color.DarkRed;
                if (sSales_Type == "Quotation") e.Appearance.ForeColor = Color.Blue;
                if (sSales_Type == "New Business") e.Appearance.ForeColor = Color.DarkRed;
            }
        }

        private void grd_D_List_View_RowCellStyle(object sender, RowCellStyleEventArgs e)
        {
            //=====
            GridView View = sender as GridView;

            string sColor_Set = View.GetRowCellDisplayText(e.RowHandle, "color_set");
            if (sColor_Set == "0")
            {
                if (e.Column.FieldName == "1m" || e.Column.FieldName == "2m" || e.Column.FieldName == "3m" || e.Column.FieldName == "4m" || e.Column.FieldName == "5m" ||
                    e.Column.FieldName == "6m" || e.Column.FieldName == "7m" || e.Column.FieldName == "8m" || e.Column.FieldName == "9m" || e.Column.FieldName == "10m" ||
                    e.Column.FieldName == "11m" || e.Column.FieldName == "12m")
                    e.Appearance.BackColor = Color.White;
            }

            if (sColor_Set == "1")
            {
                if (e.Column.FieldName == "1m" || e.Column.FieldName == "2m" || e.Column.FieldName == "3m" || e.Column.FieldName == "4m" || e.Column.FieldName == "5m" ||
                    e.Column.FieldName == "6m" || e.Column.FieldName == "7m" || e.Column.FieldName == "8m" || e.Column.FieldName == "9m" || e.Column.FieldName == "10m" ||
                    e.Column.FieldName == "11m" || e.Column.FieldName == "12m")
                    e.Appearance.BackColor = Color.WhiteSmoke;
            }

            //=====
            if (e.Column.FieldName == "sales_name") e.Appearance.ForeColor = Color.FromArgb(64, 64, 64);

        }

        private void cbo_Dept_1_Enter(object sender, EventArgs e)
        {
            //=====
            cbo_FM_Sales.Text = ""; pop_Cust_ID.Text = ""; txt_Cust_Name.Text = "";
        }

        private void cbo_Dept_1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                cmd_Search.Focus();
            }

        }

        private void cbo_Dept_2_Enter(object sender, EventArgs e)
        {
            //=====
            cbo_FM_Sales_2.Text = ""; pop_Cust_S_ID.Text = ""; txt_Cust_S_Name.Text = "";
        }

        private void cbo_Dept_2_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                cmd_S_Search.Focus();
            }
        }

        private void pnl_Meeting_Contents_Leave(object sender, EventArgs e)
        {
            //=====
            pnl_Meeting_Contents.Visible = false;
        }

        private void cmd_Quit_1_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Meeting_Contents.Visible = false;
        }

        private void pop_FM_Sales_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_Search.Focus();
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_Search.Focus();
        }

        private void cbo_Sarch_Condition_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_Search.Focus();
        }

        private void pop_FM_S_Sales_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                cmd_S_Search.Focus();
        }

        private void pnl_Meeting_Contents_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Meeting_Contents.Left += e.X - PanelMouseDownLocation.X;
                pnl_Meeting_Contents.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void pnl_Meeting_Contents_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void cmd_Quit_1_Click_1(object sender, EventArgs e)
        {
            pnl_Meeting_Contents.Visible = false;
        }

        private void cbo_Dept_1_Leave(object sender, EventArgs e)
        {
            //=====
            SqlDataReader dr_2=null;

            //=====
            string sTemp_Dept = cbo_Dept_1.Text.Trim().Substring(1, 2);
                
            //=====
            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (sTemp_Dept == "72") sDBO_Set = "FLOGIS_CHN.DBO.";

            if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "00" || cbo_Dept_1.Text.Trim().Substring(1, 2) == "99")
            {
                if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "00") dr_2 = f_co_user.Get_USER_Sales("09, 10, 12, 13, 14, 15, 16, 17, 18");
                if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "99") dr_2 = f_co_user.Get_USER_Sales("99, 50, 11");
            }
            else if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "70" || cbo_Dept_1.Text.Trim().Substring(1, 2) == "71" || cbo_Dept_1.Text.Trim().Substring(1, 2) == "72")
            {
                dr_2 = f_co_user.Get_USER_Foreign(sTemp_Dept, sDBO_Set);
            }
            else
            {
                if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "14") dr_2 = f_co_user.Get_USER_Sales("09, 10, 12, 14, 15, 16, 17, 18");
                if (cbo_Dept_1.Text.Trim().Substring(1, 2) == "13") dr_2 = f_co_user.Get_USER_Sales(" 13 ");
            }
            

            cbo_FM_Sales.Properties.Items.Clear();

            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    cbo_FM_Sales.Properties.Items.Add("[" + dr_2["USER_ID"].ToString().Trim() + "]" + " " + dr_2["USER_KNAME"].ToString().Trim());
                }
            }
            cbo_FM_Sales.Properties.Items.Add("");
            dr_2.Close();
        }

        private void cbo_Dept_2_Leave(object sender, EventArgs e)
        {
            SqlDataReader dr_2 = null;
            string sTemp_Dept = cbo_Dept_2.Text.Trim().Substring(1, 2);

            sDBO_Set = "";

            if (sTemp_Dept == "70") sDBO_Set = "FLOGIS_IND.DBO.";
            if (sTemp_Dept == "71") sDBO_Set = "FLOGIS_VNM.DBO.";
            if (sTemp_Dept == "72") sDBO_Set = "FLOGIS_CHN.DBO.";

            if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "00" || cbo_Dept_2.Text.Trim().Substring(1, 2) == "99")
            {
                if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "00") dr_2 = f_co_user.Get_USER_Sales("09, 10, 12, 13, 14, 15, 16, 17, 18");
                if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "99") dr_2 = f_co_user.Get_USER_Sales("99, 50, 11");
            }
            else if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "70" || cbo_Dept_2.Text.Trim().Substring(1, 2) == "71" || cbo_Dept_2.Text.Trim().Substring(1, 2) == "72")
            {
                dr_2 = f_co_user.Get_USER_Foreign(sTemp_Dept, sDBO_Set);
            }
            else
            {
                if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "14") dr_2 = f_co_user.Get_USER_Sales("09, 10, 12, 14, 15, 16, 17, 18");
                if (cbo_Dept_2.Text.Trim().Substring(1, 2) == "13") dr_2 = f_co_user.Get_USER_Sales("13");
            }

            cbo_FM_Sales_2.Properties.Items.Clear();

            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    cbo_FM_Sales_2.Properties.Items.Add("[" + dr_2["USER_ID"].ToString().Trim() + "]" + " " + dr_2["USER_KNAME"].ToString().Trim());
                }
            }
            cbo_FM_Sales_2.Properties.Items.Add("");
            dr_2.Close();
        }

        private void cbo_FM_Sales_Enter(object sender, EventArgs e)
        {
            pop_Cust_ID.Text = "";
        }

        private void cbo_FM_Sales_2_Enter(object sender, EventArgs e)
        {
            pop_Cust_S_ID.Text = "";
        }

        private void grd_S_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //e.RowHandle.
            
            /*string sCust_ID="", sM_Date="";

            if(e.Column.FieldName == "cust_id") sCust_ID=e.DisplayText.Trim();;
            if(e.Column.FieldName == "m_date") sM_Date=e.DisplayText.Trim().Replace("-","");

            if (e.Column.FieldName == "m_contents")
            {
                dr_view = f_om_sales_meeting.get_View_Check(sCust_ID, sM_Date, Common.comVarUserID);

                if (dr_view.HasRows)
                {
                    e.ap
                    //grd_S_List_View.SetRowCellValue(iRowHandle, "m_contents", dr_1["M_CONTENTS"].ToString());
                }
                else
                {
                    grd_S_List_View.SetRowCellValue(iRowHandle, "m_contents", dr_1["M_CONTENTS"].ToString());
                }
            }

            dr_view.Close();*/
        }

        private void grd_S_List_View_RowCellStyle(object sender, RowCellStyleEventArgs e)
        {
            string sView_Check = "", sInterest_Cust_Check;

            sView_Check = grd_S_List_View.GetRowCellDisplayText(e.RowHandle, "view_check");
            sInterest_Cust_Check = grd_S_List_View.GetRowCellDisplayText(e.RowHandle, "c_cust_chkeck");
            
            if (e.Column.FieldName == "m_contents")
            {
                //if (grd_S_List_View.GetRowCellValue(e.RowHandle, "view_check").ToString() == "Y")
                if (sView_Check == "Y")
                    e.Appearance.ForeColor = Color.Blue;
                else
                    e.Appearance.ForeColor = Color.Gray;
            }

            if (e.Column.FieldName == "cust_name")
            {
                if (sInterest_Cust_Check == "Y")
                    e.Appearance.BackColor = Color.Pink;
            }
        }

        private void cmd_I_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        public void cmd_I_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sDBO_Set;
            string sCust_ID, sCust_Name, sDate_1, sDate_2, sSales_ID;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sDate_1 = dtm_I_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate_2 = dtm_I_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            Common.grid_Clear(grd_I_List, _tbl_I_Cust);
            mem_Contents.Text = "";

            //=====
            sDBO_Set = "";

            //=====
            SqlDataReader dr_1, dr_2, dr_3;

            //=====
            dr_1 = f_om_sales.get_Sales_3(sDBO_Set, "Y");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sCust_ID = dr_1["CUST_ID"].ToString().Trim();
                    sCust_Name = dr_1["CUST_NAME"].ToString().Trim();

                    //=====
                    grd_I_List_View.AddNewRow();
                    iRowHandle = grd_I_List_View.GetRowHandle(grd_I_List_View.DataRowCount);

                    grd_I_List_View.SetRowCellValue(iRowHandle, "cust_id", sCust_ID);
                    grd_I_List_View.SetRowCellValue(iRowHandle, "cust_name", sCust_Name);

                    //=====
                    dr_2 = f_om_sales_meeting.get_Cust_Meeting(sDate_1, sDate_2, sCust_ID, sDBO_Set);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //=====
                            sSales_ID = dr_2["SALES_ID"].ToString().Trim();

                            //=====
                            grd_I_List_View.SetRowCellValue(iRowHandle, "m_date", Common.convert_8_DateTime(dr_2["M_DATE"].ToString().Trim()));
                            grd_I_List_View.SetRowCellValue(iRowHandle, "m_contents", dr_2["M_CONTENTS"].ToString().Trim());

                            //=====
                            dr_3 = f_co_user.get_USER(sSales_ID);
                            if (dr_3.HasRows)
                            {
                                dr_3.Read();

                                grd_I_List_View.SetRowCellValue(iRowHandle, "sales_name", dr_3["USER_KNAME"].ToString().Trim());
                            }
                            dr_3.Close();

                            Application.DoEvents();
                        }
                    }
                    dr_2.Close();
                }
            }
            dr_1.Close();
            grd_I_List_View.RefreshData();
            grd_I_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void grd_I_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sCUST_ID, sDBO_Loc = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            iRowHandle = grd_I_List_View.FocusedRowHandle;

            //=====
            if (iRowHandle >= 0)
            {
                //=====
                sCUST_ID = grd_I_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString();

                //=====
                frmSales_Input_old frm = new frmSales_Input_old();
                frm.MdiParent = this.MdiParent;
                frm.Show();

                if (sCUST_ID.Substring(0, 2) == "T1")
                    frm.chk_Temp.Checked = true;
                else
                    frm.chk_Temp.Checked = false;

                frm.pop_Cust_ID.Text = sCUST_ID;

                if (grd_I_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "") sDBO_Loc = "KOR";
                if (grd_I_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_IND.DBO.") sDBO_Loc = "IND";
                if (grd_I_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_VNM.DBO.") sDBO_Loc = "VNM";
                if (grd_I_List_View.GetRowCellValue(iRowHandle, "dbo_set").ToString().Trim() == "FLOGIS_CHN.DBO.") sDBO_Loc = "CHN";

                frm.cbo_Gubun_DBO.Text = sDBO_Loc;

                frm.cmd_Search_Click(null, null);
            }
            
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_I_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            mem_Contents.Text = "";

            //=====
            iRowHandle = grd_I_List_View.FocusedRowHandle;

            //=====
            if (iRowHandle >= 0)
            {
                //=====
                mem_Contents.Text = grd_I_List_View.GetRowCellValue(iRowHandle, "m_contents").ToString().Trim();
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void pnl_Meeting_Contents_MouseDown_1(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation_1 = e.Location;
        }

        private void pnl_Meeting_Contents_MouseMove_1(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Meeting_Contents.Left += e.X - PanelMouseDownLocation_1.X;
                pnl_Meeting_Contents.Top += e.Y - PanelMouseDownLocation_1.Y;
            }
        }

        





    }
}