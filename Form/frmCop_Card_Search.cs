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
using F_LOGIS_CODE.CommonA;
using OMS.SQL;
using System.Data.SqlClient;
using F_LOGIS_CODE.SQL;
using System.IO;
using OMS.Report;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Columns;
using DevExpress.XtraGrid.Views.Grid.ViewInfo;
using System.Globalization;
using DevExpress.XtraSplashScreen;

namespace OMS.Form
{
    public partial class frmCop_Card_Search : DevExpress.XtraEditors.XtraForm
    {
        DataTable _tbl = new DataTable();
        DataTable dt_Sales = new DataTable();
        SqlDataReader dr_1;

        public frmCop_Card_Search()
        {
            InitializeComponent();

            grd_List.DataSource = CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("iss_date", typeof(string));
            _tbl.Columns.Add("card_number", typeof(string));
            _tbl.Columns.Add("cop_name", typeof(string));
            _tbl.Columns.Add("cop_pic", typeof(string));
            _tbl.Columns.Add("cop_use", typeof(string));
            _tbl.Columns.Add("amount", typeof(double));
            _tbl.Columns.Add("use_reason", typeof(string));
            _tbl.Columns.Add("w_id", typeof(string));
            _tbl.Columns.Add("w_name", typeof(string));
            _tbl.Columns.Add("w_dt", typeof(string));

            return _tbl;
        }

        private void frmCop_Card_Search_Load(object sender, EventArgs e)
        {
            SqlDataReader dr_User;
            Boolean bCheck=false;
            string UserName ="";

            UserName=Common.comVarUser_K_Name;
            pop_FM_Sales.Text = Common.comVarUserID;
            txt_FM_Sales_Name.Text = Common.comVarUser_K_Name;
            dtm_Date1.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + "01";
            dtm_Date2.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);

            //=====
            if (Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" ||
                Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀" || Common.comVarUserID == "HDY")
            {
                pop_FM_Sales.Properties.ReadOnly = false;
                pop_FM_Sales.Properties.Appearance.BackColor = Color.White;
            }

            //=====
            dr_User = f_sl_cop_card_list.get_User(UserName);
            if (dr_User.HasRows) //개인 카드 소지자인 경우.
            {
                bCheck = true;
            }
            dr_User.Close();

            //=====
            dr_1 = f_sl_cop_card_list.get_Category();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    cbo_category.Properties.Items.Add(dr_1["category"].ToString().Trim());
                }
            }
            dr_1.Close();

            if (bCheck == false) cbo_category.Properties.Items.Remove("개인");

            Application.DoEvents();
        }


        public void cmd_Search_Click(object sender, EventArgs e)
        {
            int iRowHandle = 0, iCount=0;
            string sDate1 = "", sDate2 = "", sSalesMan="",  sCategory = "", sDivision = "", sCard_Number = "";
            
            sDate1 = dtm_Date1.Text.Trim().Replace("-","");
            sDate2 = dtm_Date2.Text.Trim().Replace("-","");
            sSalesMan = pop_FM_Sales.Text.Trim();
            sCategory = cbo_category.Text.Trim();
            sDivision = cbo_division.Text.Trim();
            sCard_Number = cbo_card_number.Text.Trim().Replace("-","");
            lbl_Count.Text = "0";

            //=====
            if (sDate1 == "" || sDate2 == "")
            {
                XtraMessageBox.Show("조회에 필요한 필수 항목에 Date 가 누락 되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
            }
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

             //=====
            if (Common.comVarUserID == "RKM" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀")
            {
                dr_1 = f_sl_cop.get_Cop_Card(sDate1, sDate2, sSalesMan, sCategory, sDivision, sCard_Number);
            }
            else
            {
                dr_1 = f_sl_cop.get_Cop_Card_NOT_IN_User(sDate1, sDate2, sSalesMan, sCategory, sDivision, sCard_Number, "나경문");
            }
            

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "seq", dr_1["seq"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "iss_date", Common.convert_8_DateTime(dr_1["iss_date"].ToString().Trim()));
                    sCard_Number = dr_1["card_number"].ToString().Trim();
                    grd_List_View.SetRowCellValue(iRowHandle, "card_number", sCard_Number.Substring(0,4)+"-"+sCard_Number.Substring(4,4)+"-"+sCard_Number.Substring(8,4)+"-"+sCard_Number.Substring(12,4));
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_name", dr_1["cop_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_pic", dr_1["cop_pic"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cop_use", dr_1["cop_use"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "amount", double.Parse(dr_1["amount"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "use_reason", dr_1["use_reason"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "w_id", dr_1["w_id"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "w_name", dr_1["w_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "w_dt", Common.convert_8_DateTime(dr_1["w_dt"].ToString().Trim()));
                    iCount++;

                    lbl_Count.Text = iCount.ToString();
                }
            }
            dr_1.Close();

            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.Columns["w_name"].GroupIndex = 1;
            grd_List_View.FocusedRowHandle = 0;

            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }
        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarUserID == "RKM" || Common.comVarUserDEPT =="관리팀" ||Common.comVarUserDEPT =="전산팀")
            {
                dt_Sales = f_sl_cop_card_list.get_Division_dt("개인", "");  
            }
            else
            {
                dt_Sales = f_sl_cop_card_list.get_Division_dt_NOT_IN_User("개인", "", "나경문");
            }

            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";


            grd_Help1.DataSource = dt_Sales;

            lbl_Title.Text = "[ SalesMan CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }


        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            string sTitle = "";
            sTitle = lbl_Title.Text.Trim();

            if (e.KeyCode == Keys.Enter)
            {
                if (sTitle == "[ SalesMan CODE ]")
                {
                    search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE");
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            switch (sArg_Flag)
            {
                case "THREE" : 
                    //=====
                    DataRow[] dr_Imsi = dt_Sales.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;
            }

        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;
            string sName = null;
            string sTitle = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();
                sName = grd_Help1_View.GetRowCellValue(rowHandle, col_Name1).ToString().Trim();
            }

            //=====
            sTitle = lbl_Title.Text.Trim();
            if(sTitle ==  "[ SalesMan CODE ]")
            { 
                pop_FM_Sales.Text = sCode; 
            }
  
            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            pop_FM_Sales.ClosePopup();
            dt_Sales.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void pop_FM_Sales_Enter(object sender, EventArgs e)
        {
            if (Common.comVarUserID == "HHK" || Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" ||
                Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀" || Common.comVarUserID == "HDY")
            {
                pop_FM_Sales.Properties.PopupControl = pop_Help1;
            }
            
        }

        private void pop_FM_Sales_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (Common.comVarUserID == "HHK" || Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" ||
                Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀" || Common.comVarUserID == "HDY")
            {
                
                if (e.KeyCode == Keys.Enter)
                {
                    //=====
                    if (pop_FM_Sales.Text == "")
                    {
                        pop_FM_Sales.Text = "";
                        txt_FM_Sales_Name.Text = "";
                        pop_FM_Sales.Focus();
                        return;
                    }

                    dr_1 = f_co_user.get_USER_SALESMAN(pop_FM_Sales.Text.Trim());

                    //=====
                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                            txt_FM_Sales_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                        }
                    }
                    else
                    {
                        XtraMessageBox.Show("SalesMan Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        txt_FM_Sales_Name.Text = "";
                        pop_FM_Sales.Text = "";
                        pop_FM_Sales.Focus();
                    }
                    dr_1.Close();
                }

                if (pop_FM_Sales.Text.Trim() == "RKM")
                {
                    if (Common.comVarUserID == "HHK" || Common.comVarUserID == "HDY")
                    {
                        pop_FM_Sales.Text = "";
                        txt_FM_Sales_Name.Text = "";
                    }
                }
                
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmdExcel_Click(object sender, EventArgs e)
        {
            //===== 이전 법인카드 양식은 정하윤 과장 요청으로 사용중지. 법인카드 양식에 모든 사용자가 나와야 하는데 로그인 한 본인 이름으만 양식이 출력되어 관리팀에서 사용할 수 없음.
            //make_Print_PDF("EXCEL");

            //=====
            grd_List_View.Columns[8].Visible = false;
            grd_List_View.Columns[10].Visible = false;

            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Card_Search" + DateTime.Now.ToString("_yyyyMMdd_hhmmss");
            
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_List_View.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }

            grd_List_View.Columns[8].Visible = true;
            grd_List_View.Columns[10].Visible = true;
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

        private void make_Print_PDF_1(string sFlag)
        {
            DataTable dt = new DataTable();
            string sIss_Date = "";
            string sTotal_Imsi = "";
            int iTotal = 0;
            //bool bCheck = false;

            //=====
            Cop_Card rp = new Cop_Card();
            ReportPrintTool rt = new ReportPrintTool(rp);
            rp.PaperKind = System.Drawing.Printing.PaperKind.A4Rotated;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            foreach (GridColumn column in grd_List_View.VisibleColumns)
            {
                dt.Columns.Add(column.FieldName, column.ColumnType);
            }
            for (int i = 0; i < grd_List_View.DataRowCount; i++)
            {
                DataRow row = dt.NewRow();

                foreach (GridColumn column in grd_List_View.VisibleColumns)
                {
                    if (column.ToString() == "영업일자")
                    {
                        sIss_Date = grd_List_View.GetRowCellValue(i, column).ToString().Trim().Replace("-", "");
                        row[column.FieldName] = sIss_Date.Substring(4, 2) + "월 " + sIss_Date.Substring(6, 2) + "일";
                    }
                    else
                    {
                        if (column.ToString() == "사용금액")
                        {
                            sTotal_Imsi = grd_List_View.GetRowCellValue(i, column).ToString().Trim().Replace(",", "");
                            iTotal = iTotal + Convert.ToInt32(sTotal_Imsi);
                        }
                        row[column.FieldName] = grd_List_View.GetRowCellValue(i, column);
                    }
                }
                dt.Rows.Add(row);
            }
            //grd_Print_View.Bands[3].Caption = Common.comVarUser_K_Name;
            grd_Print.DataSource = dt;
            grd_Print.Refresh();

            //=====
            //rp.xr_Total.Text = Common.convert_Number_Format(iTotal.ToString().Trim()); 
            //rp.xr_User_Name.Text = Common.comVarUser_K_Name;
            rp.xr_Today.Text = DateTime.Now.ToString("yyyy년 MM월 dd일");

            if (grd_Print_View.DataRowCount > 0)
            {
                rp.printableComponentContainer1.PrintableComponent = grd_Print;
            }

            if (sFlag == "EXCEL")
            {
                //=====
                SaveFileDialog dlg = new SaveFileDialog();
                dlg.Filter = "*.xlsx|";
                dlg.FileName = "법인 카드 사용 내역서_" + DateTime.Now.ToString("_yyyyMMdd_hhmmss");
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    rp.ExportToXlsx(dlg.FileName + ".xlsx");
                    Application.DoEvents();
                    XtraMessageBox.Show("Excel File has been created.", "[ Create ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }

            if (sFlag == "PRINT")
            {
                rp.ShowPreview();
            }

        }

        private void cbo_category_SelectedValueChanged(object sender, EventArgs e)
        {
            SqlDataReader dr_1;
            string sCategory = "", UserName ="";
            sCategory = cbo_category.Text.Trim();

            cbo_division.Properties.Items.Clear();
            cbo_division.SelectedItem = null;
            cbo_card_number.Properties.Items.Clear();
            cbo_card_number.SelectedItem = null;

            UserName = Common.comVarUser_K_Name;

            if (sCategory != "")
            {
                if (sCategory == "개인")
                {
                    if (Common.comVarUserID == "HHK" || Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" ||
                        Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀" || Common.comVarUserID == "HDY")
                    {
                        UserName = "";
                    }
                }
                else
                {
                    UserName = "";
                }
                dr_1 = f_sl_cop_card_list.get_Division(sCategory, UserName);

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        cbo_division.Properties.Items.Add(dr_1["division"].ToString().Trim());
                    }
                }
                dr_1.Close();

            }

            if (cbo_division.Properties.Items.Count == 1)
            {
                cbo_division.SelectedIndex = 0;
            }
        }

        private void cbo_division_SelectedValueChanged(object sender, EventArgs e)
        {
            SqlDataReader dr_1;
            string sCategory = "", sDivision = "", sCard_Number = "";
            sCategory = cbo_category.Text.Trim();
            sDivision = cbo_division.Text.Trim();

            if (sCategory != "" && sDivision != "")
            {
                dr_1 = f_sl_cop_card_list.get_Card_Number(sCategory, sDivision, "DESC");

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        sCard_Number = dr_1["card_number"].ToString().Trim();
                        sCard_Number = sCard_Number.Substring(0, 4) + "-" + sCard_Number.Substring(4, 4) + "-" + sCard_Number.Substring(8, 4) + "-" + sCard_Number.Substring(12, 4);
                        cbo_card_number.Properties.Items.Add(sCard_Number);
                    }
                }
                dr_1.Close();
            }
            else
            {
                cbo_card_number.Properties.Items.Clear();
                cbo_card_number.SelectedItem = null;
            }

            if (cbo_card_number.Properties.Items.Count >= 1)
            {
                cbo_card_number.SelectedIndex = 0;
            }
        }

        private void pop_FM_Sales_Leave(object sender, EventArgs e)
        {
            //=====
            if (Common.comVarUserID == "HHK" || Common.comVarUserID == "RKM" || Common.comVarUserID == "SBJ" || Common.comVarUserDEPT == "전산팀" ||
                Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀" || Common.comVarUserID == "HDY")
            {
                //=====
                if (pop_FM_Sales.Text == "")
                {
                    pop_FM_Sales.Text = "";
                    txt_FM_Sales_Name.Text = "";
                    //pop_FM_Sales.Focus();
                    return;
                }

                dr_1 = f_co_user.get_USER_SALESMAN(pop_FM_Sales.Text.Trim());

                //=====
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        txt_FM_Sales_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                    }
                }
                else
                {
                    XtraMessageBox.Show("SalesMan Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_FM_Sales_Name.Text = "";
                    pop_FM_Sales.Text = "";
                    pop_FM_Sales.Focus();
                }
                dr_1.Close();
            }
           
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            //=====
            Cop_Card rp = new Cop_Card();
            ReportPrintTool rt = new ReportPrintTool(rp);

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            rp.xr_Today.Text = DateTime.Now.ToString("yyyy년 MM월 dd일");
            rp.xr_Date1.Text = dtm_Date1.Text.Trim();
            rp.xr_Date2.Text = dtm_Date2.Text.Trim();

            if (grd_List_View.DataRowCount > 0)
            {
                rp.printableComponentContainer1.PrintableComponent = grd_List;
            }

            rp.ShowPreview();
        }
    }
}