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
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using System.IO;
using DevExpress.XtraGrid.Columns;
using DevExpress.XtraReports.UI;
using OMS.Report;

namespace OMS.Form
{
    public partial class frmCop_CAR_Operation : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable _tbl_p = new DataTable();
        DataTable dt_User;

        public frmCop_CAR_Operation()
        {
            InitializeComponent();

            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("op_date", typeof(string));
            _tbl.Columns.Add("car_reg_no", typeof(string));
            _tbl.Columns.Add("op_id", typeof(string));
            _tbl.Columns.Add("op_dept", typeof(string));
            _tbl.Columns.Add("op_name", typeof(string));
            _tbl.Columns.Add("op_classification", typeof(string));

            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("dest", typeof(string));
            _tbl.Columns.Add("st_place", typeof(string));
            _tbl.Columns.Add("st_dest_nu_km", typeof(string));
            _tbl.Columns.Add("ed_place", typeof(string));
            _tbl.Columns.Add("ed_dest_nu_km", typeof(string));
            _tbl.Columns.Add("total_km", typeof(string));
            _tbl.Columns.Add("personal_km", typeof(string));
            _tbl.Columns.Add("go_off_km", typeof(string));
            _tbl.Columns.Add("work_km", typeof(string));

            return _tbl;
        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {
            
        }
        private void pop_OP_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_User = f_co_user.Get_USER();

            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_User;

            lbl_Title.Text = "[ USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            string sDate1="", sDate2="", sOP_ID="", sOP_Name="", sOP_Classification = "", sCar_Type="", sCar_ID="", sCar_Reg_No="", sStart_Km = "" , sDest_Km = "";
            int iRowHandle, iCount = 0;
            double dTotal_km = 0;

            SqlDataReader dr_1, dr_2;
            DataTable dt_DEPT;

            //=====
            sDate1=dtm_Date1.Text.Trim().Replace("-","");
            sDate2=dtm_Date2.Text.Trim().Replace("-","");
            sOP_ID=pop_OP_ID.Text.Trim();
            sOP_Name = txt_OP_Name.Text.Trim();
            sOP_Classification = cbo_Classification.Text.Trim(); if (sOP_Classification == "전체") sOP_Classification = "";
            sCar_ID = cbo_Car_ID.Text.Trim();
            sCar_Reg_No = txt_Car_Reg_No.Text.Trim();
            lbl_Count.Text = "0";

            if (sDate1 == "" || sDate2 == "")
            {
                XtraMessageBox.Show("조회에 필요한 필수 항목에 Date 가 누락 되었습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();

            grd_List_View.ClearColumnsFilter();
            //grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            //=====
            dr_1 = f_sl_cop_car_sub.get_Cop_Car_Sub(sDate1, sDate2, sOP_ID, sOP_Classification, sCar_ID);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
                    
                    sStart_Km = dr_1["start_dest_nu_km"].ToString().Trim();
                    sDest_Km = dr_1["dest_nu_km"].ToString().Trim();
                    sOP_Classification = dr_1["op_classification"].ToString().Trim();

                    grd_List_View.SetRowCellValue(iRowHandle, "op_date", dr_1["op_date"].ToString().Trim().Substring(0, 4) + "-" + dr_1["op_date"].ToString().Trim().Substring(4, 2) + "-" + dr_1["op_date"].ToString().Trim().Substring(6, 2));
                    grd_List_View.SetRowCellValue(iRowHandle, "car_reg_no", dr_1["car_reg_no"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_id", dr_1["op_id"].ToString().Trim());

                    dr_2 = f_co_user.get_USER(dr_1["op_id"].ToString().Trim());
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        dt_DEPT = f_co_dept.get_Dept(dr_2["dept_id"].ToString().Trim());

                        grd_List_View.SetRowCellValue(iRowHandle, "op_dept", dt_DEPT.Rows[0]["DEPT_NAME"].ToString().Trim());
                    }
                    dr_2.Close();

                    grd_List_View.SetRowCellValue(iRowHandle, "op_name", dr_1["op_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_classification", sOP_Classification);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", dr_1["cust_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "dest", dr_1["dest"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "st_place", "포맨해운항공");
                    grd_List_View.SetRowCellValue(iRowHandle, "st_dest_nu_km", Common.convert_Number_Format(sStart_Km));
                    grd_List_View.SetRowCellValue(iRowHandle, "ed_place", dr_1["dest"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "ed_dest_nu_km", Common.convert_Number_Format(sDest_Km));
                    grd_List_View.SetRowCellValue(iRowHandle, "go_off_work", "0");

                    //sTotal_Km = (double.Parse(sTotal_Km) + double.Parse(sDest_Km)).ToString().Trim();

                    if (sDest_Km != "" && sStart_Km != "")
                    {
                        dTotal_km = Convert.ToInt32(sDest_Km) - Convert.ToInt32(sStart_Km);
                        grd_List_View.SetRowCellValue(iRowHandle, "total_km", Common.convert_Number_Format(dTotal_km.ToString().Trim()));
                    }
                    else
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "total_km", "0");
                    }

                    grd_List_View.SetRowCellValue(iRowHandle, "work_km", "0");
                    grd_List_View.SetRowCellValue(iRowHandle, "personal_km", "0");
                    grd_List_View.SetRowCellValue(iRowHandle, "go_off_km", "0");

                    if (sOP_Classification == "개인용")
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "personal_km", Common.convert_Number_Format(dTotal_km.ToString().Trim()));
                    }
                    if (sOP_Classification == "업무용")
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "work_km", Common.convert_Number_Format(dTotal_km.ToString().Trim()));
                    }
                    if (sOP_Classification == "출퇴근용")
                    {
                        grd_List_View.SetRowCellValue(iRowHandle, "go_off_km", Common.convert_Number_Format(dTotal_km.ToString().Trim()));
                    }
                    iCount++;
                    lbl_Count.Text = iCount.ToString();
                }
            }
            dr_1.Close();

            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            //rd_op_name.Checked = true;
            grd_List_View.FocusedRowHandle = 0;
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_OP_ID_Enter(object sender, EventArgs e)
        {
            pop_OP_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_OP_ID_KeyDown(object sender, KeyEventArgs e)
        {
            SqlDataReader dr_1;
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_OP_ID.Text == "")
                {
                    pop_OP_ID.Text = "";
                    txt_OP_Name.Text = "";
                    pop_OP_ID.Focus();
                    return;
                }

                //=====
                if(Common.comVarUser_K_Name=="서민성")
                {

                }

                //=====
                dr_1 = f_co_user.get_USER(pop_OP_ID.Text.Trim());
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        txt_OP_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                    }
                }
                else
                {
                    XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_OP_Name.Text = "";
                    pop_OP_ID.Text = "";
                    pop_OP_ID.Focus();
                }
                dr_1.Close();
            }
        }

        private void pop_OP_ID_Leave(object sender, EventArgs e)
        {
            //pop_OP_ID.Properties.PopupControl = pop_Help1;
            //=====
            SqlDataReader dr_1;

            if (pop_OP_ID.Text == "")
            {
                pop_OP_ID.Text = "";
                txt_OP_Name.Text = "";
                return;
            }

            dr_1 = f_co_user.get_USER(pop_OP_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    txt_OP_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                }
            }
            else
            {
                XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_OP_Name.Text = "";
                pop_OP_ID.Text = "";
                pop_OP_ID.Focus();
            }
            dr_1.Close();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            string sTitle = "";
            sTitle = lbl_Title.Text.Trim();

            if (e.KeyCode == Keys.Enter)
            {
                switch (sTitle)
                {
                    case "[ USER CODE ]":
                        search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "", txt_DESC.Text.Trim(), "THREE");
                        break;
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4, string sArg_Key, string sArg_Flag)
        {
            DataRow[] dr_Imsi;

            switch (sArg_Flag)
            {
                case "THREE":
                    //=====
                    dr_Imsi = dt_User.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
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
            switch (lbl_Title.Text.Trim())
            {
                case "[ USER CODE ]":
                    pop_OP_ID.Text = sCode;
                    break;
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            pop_OP_ID.ClosePopup();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);

            }
        }

        private void frmCop_CAR_Operation_Load(object sender, EventArgs e)
        {
            SqlDataReader dr_REG_NO_1;
            dtm_Date1.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + "01";
            dtm_Date2.Text = Common.comVarUserDate.Substring(0, 4) + "-" + Common.comVarUserDate.Substring(4, 2) + "-" + Common.comVarUserDate.Substring(6, 2);
            pop_OP_ID.Text = Common.comVarUserID;
            txt_OP_Name.Text = Common.comVarUser_K_Name;
            grd_List_View.Columns["car_reg_no"].GroupIndex = 1;
            
            //=====
            //dr_REG_NO_1 = f_sl_cop_car_kind.get_Car_Reg_No_1();
            dr_REG_NO_1 = f_sl_cop_car_kind.get_Car_Id();

            if (dr_REG_NO_1.HasRows)
            {
                while (dr_REG_NO_1.Read())
                {
                    cbo_Car_ID.Properties.Items.Add(dr_REG_NO_1["car_reg_no_1"].ToString().Trim());
                }
            }
            dr_REG_NO_1.Close();

            if (Common.comVarUserID == "HHK" || Common.comVarUserID == "RKM" || Common.comVarUserDEPT == "전산팀" || Common.comVarUserID == "LYS" || Common.comVarUserDEPT=="관리팀")
            {
                pop_OP_ID.Properties.ReadOnly = false;
                pop_OP_ID.Properties.Appearance.BackColor = Color.White;
            }

            Application.DoEvents();
        }

        private void cbo_Car_ID_Properties_Leave(object sender, EventArgs e)
        {
            string sCar_Reg_No = "";
            sCar_Reg_No = f_sl_cop_car_kind.get_Car_Reg_No(cbo_Car_ID.Text.Trim());
            if (cbo_Car_ID.Text.Trim() == "")
            {
                sCar_Reg_No = "";
            }
            txt_Car_Reg_No.Text = sCar_Reg_No;
        }

       

        private void rd_op_name_CheckedChanged(object sender, EventArgs e)
        {
            if (rd_op_name.Checked == true)
            {
                rd_car_reg_no.Checked = false;
                grd_List.RefreshDataSource();
                grd_List_View.Columns["car_reg_no"].GroupIndex = -1;
                grd_List_View.Columns["op_name"].GroupIndex = 1;
                grd_List_View.FocusedRowHandle = 0;
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            if (rd_car_reg_no.Checked == true)
            {
                rd_op_name.Checked = false;
                grd_List.RefreshDataSource();
                grd_List_View.Columns["op_name"].GroupIndex = -1;
                
                grd_List_View.Columns["car_reg_no"].GroupIndex = 1;
                grd_List_View.FocusedRowHandle = 0;
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void cmd_Excel_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            Boolean bChk = false;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            foreach (GridColumn column in grd_List_View.VisibleColumns)
            {
                dt.Columns.Add(column.FieldName, column.ColumnType);
            }
            for (int i = 0; i < grd_List_View.DataRowCount; i++)
            {
                DataRow row = dt.NewRow();

                foreach (GridColumn column in grd_List_View.Columns)
                {

                    if (column.FieldName == "cust_name" && grd_List_View.GetRowCellValue(i, column).ToString().Trim() == "미정")
                    {
                        bChk = true;
                    }

                    //=====
                    if (column.FieldName == "dest")
                    {
                        if (bChk == true)
                        {
                            row["cust_name"] = grd_List_View.GetRowCellValue(i, column);
                            bChk = false;
                        }
                    }
                    else
                    { 
                        row[column.FieldName] = grd_List_View.GetRowCellValue(i, column);
                    }
                }
                dt.Rows.Add(row);
            }
            grd_Print.DataSource = dt;
            grd_Print.Refresh();


            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Potentiometer" + DateTime.Now.ToString("_yyyyMMdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                grd_Print_View.ExportToXlsx(dlg.FileName);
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

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Print_Click(object sender, EventArgs e)
        {
            string sCar_Type="", sCar_ID="", sTotal_Km = "0", sTotal_Work_Km = "0";
            string sTemp, sDest = "", sOP_Classification="";
            double dUse_Rate;
            DataTable dt = new DataTable();

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //===== 차종
            sCar_ID = cbo_Car_ID.Text.Trim();
            if (sCar_ID != "")
            {
                sCar_Type = f_sl_cop_car_kind.get_Car_Type(sCar_ID);
            }
            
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
                    row[column.FieldName] = grd_List_View.GetRowCellValue(i, column);

                    if (column.FieldName == "total_km") //===== 운행 구분에 따라 주행거리 넣기
                    {
                        sTemp = grd_List_View.GetRowCellValue(i, "total_km").ToString().Trim(); if (sTemp == "") sTemp = "0";
                        sTotal_Km = (double.Parse(sTotal_Km) + double.Parse(sTemp)).ToString().Trim();
                        //=====
                        sOP_Classification = grd_List_View.GetRowCellValue(i, "op_classification").ToString().Trim();
                        if (sOP_Classification == "업무용")
                        {
                            row["work_km"] = Common.convert_Number_Format(sTemp);
                            sTotal_Work_Km = (double.Parse(sTotal_Work_Km) + double.Parse(sTemp)).ToString().Trim();
                        }

                        if (sOP_Classification == "출퇴근용")
                        {
                            row["go_off_km"] = Common.convert_Number_Format(sTemp);
                            sTotal_Work_Km = (double.Parse(sTotal_Work_Km) + double.Parse(sTemp)).ToString().Trim();
                        }

                        if (sOP_Classification == "개인용")
                        {
                            row["personal_km"] = Common.convert_Number_Format(sTemp);
                        }
                        
                    }

                    //=====
                    if (column.FieldName == "cust_name") //==== 업체명이 '미정'인 경우 비고에 업체명이 아닌 도착지 입력.
                    {
                        sDest = grd_List_View.GetRowCellValue(i, "cust_name").ToString().Trim();
                        if (sDest == "미정")
                        {
                            sDest = grd_List_View.GetRowCellValue(i, "dest").ToString().Trim();
                        }

                        //===== 운행이 업무용이 아닌 경우(개인용, 출퇴근용) 비고에 도착지 공란.
                        sOP_Classification = grd_List_View.GetRowCellValue(i, "op_classification").ToString().Trim();
                        if (sOP_Classification != "업무용")
                        {
                            sDest = "";
                        }

                        row[column.FieldName] = sDest;
                    }
                }
                dt.Rows.Add(row);
            }
            grd_Print.DataSource = dt;
            grd_Print.Refresh();


            //=====
            Cop_Car rp = new Cop_Car();
            ReportPrintTool rt = new ReportPrintTool(rp);

            rp.Grid_Control = grd_Print;
            rp.xr_Date.Text = dtm_Date1.Text.Replace("-", ".") + " ~ " + dtm_Date2.Text.Replace("-", ".");
            rp.xr_Car_Type.Text = sCar_Type;
            rp.xr_Car_Reg_No.Text = txt_Car_Reg_No.Text;
            rp.xr_Total_Km.Text = Common.convert_Number_Format(sTotal_Km)+"km";
            rp.xr_Total_Work_Km.Text = Common.convert_Number_Format(sTotal_Work_Km)+"km";  

            dUse_Rate = (double.Parse(sTotal_Work_Km) / double.Parse(sTotal_Km) * 100);
            if (dUse_Rate == 1) rp.xr_Use_Rate.Text = "100%";
            else rp.xr_Use_Rate.Text = Common.convert_Number_Format(dUse_Rate.ToString().Trim()) + "%";


            rp.ShowPreview();
        }

    }
}