using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;

using DevExpress.Utils;
using DevExpress.XtraSplashScreen;
using DevExpress.XtraEditors;

using OMS.SQL;
using System.IO;

namespace OMS.Form
{
    public partial class frmWebFmolsLog_Kakao : DevExpress.XtraEditors.XtraForm
    {
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();


        public frmWebFmolsLog_Kakao()
        {
            InitializeComponent();
            CreateTable();
            Log_CreateTable();
        }

        private void CreateTable()
        {
            //=====
            int iColumn_Count;
            string sToday, sYear, sMonth, sMonth_Temp, sColumn_Name;
            
            //=====
            sToday = DateTime.Today.ToString("yyyy-MM-dd");
            sYear = sToday.Substring(0, 4);
            sMonth = sToday.Substring(5, 2);

            //=====           
            _tbl.Columns.Add("company_name", typeof(string));           
            _tbl.Columns.Add("ptn_type", typeof(string));

            grd_List_View.Columns.AddVisible("company_name");
            grd_List_View.Columns[0].FieldName = "company_name";
            grd_List_View.Columns[0].Caption = "Company Name";
            grd_List_View.Columns[0].VisibleIndex = 0;
            grd_List_View.Columns[0].Width = 250;
            grd_List_View.Columns[0].AppearanceHeader.TextOptions.HAlignment = HorzAlignment.Center;
            grd_List_View.Columns[0].AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F);
            grd_List_View.Columns[0].AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F);
            grd_List_View.Columns[0].Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            grd_List_View.Columns[0].OptionsColumn.AllowEdit = false;         

            grd_List_View.Columns.AddVisible("ptn_type");
            grd_List_View.Columns[1].FieldName = "ptn_type";
            grd_List_View.Columns[1].Caption = "Type";
            grd_List_View.Columns[1].VisibleIndex = 1;
            grd_List_View.Columns[1].Width = 70;
            grd_List_View.Columns[1].AppearanceHeader.TextOptions.HAlignment = HorzAlignment.Center;
            grd_List_View.Columns[1].AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F); //==== , System.Drawing.FontStyle.Bold
            grd_List_View.Columns[1].AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F);
            grd_List_View.Columns[1].Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            grd_List_View.Columns[1].OptionsColumn.AllowEdit = false;
                    
            iColumn_Count = 2;
            for (int i = 2019; i <= int.Parse(sYear); i++)
            {
                for (int j = 1; j <= 12; j++)
                {
                    if (int.Parse(sYear) == i && int.Parse(sMonth) < j)
                    {
                        j = 13;
                    }
                    else
                    {
                        if (j < 10)
                            sMonth_Temp = "0" + j.ToString();
                        else
                            sMonth_Temp = j.ToString();
                        sColumn_Name = i.ToString() + sMonth_Temp;

                        grd_List_View.Columns.AddVisible(sColumn_Name);
                        grd_List_View.Columns[iColumn_Count].FieldName = sColumn_Name;
                        grd_List_View.Columns[iColumn_Count].Caption = i.ToString() + "." + sMonth_Temp;
                        grd_List_View.Columns[iColumn_Count].VisibleIndex = iColumn_Count;
                        grd_List_View.Columns[iColumn_Count].Width = 55;
                        grd_List_View.Columns[iColumn_Count].AppearanceHeader.TextOptions.HAlignment = HorzAlignment.Center;
                        grd_List_View.Columns[iColumn_Count].AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F);
                        grd_List_View.Columns[iColumn_Count].AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F);
                        grd_List_View.Columns[iColumn_Count].AppearanceCell.TextOptions.HAlignment = HorzAlignment.Far;
                        grd_List_View.Columns[iColumn_Count].OptionsColumn.AllowEdit = false;

                        //===== 
                        _tbl.Columns.Add(sColumn_Name, typeof(string));

                        iColumn_Count++;

                    }
                }

            }
            
        }

        private void Log_CreateTable()
        {
            //=====
            _tbl_Log.Columns.Add("seq", typeof(string));
            _tbl_Log.Columns.Add("user_id", typeof(string));
            _tbl_Log.Columns.Add("user_company", typeof(string));
            _tbl_Log.Columns.Add("hbl_no", typeof(string));
            _tbl_Log.Columns.Add("ip_address", typeof(string));
            _tbl_Log.Columns.Add("login_date", typeof(string));            
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sCompany_Name, sCust_Type;
          
            //=====
            SplashScreenManager.ShowForm(this, typeof(F_LOGIS_CODE.WaitForm1), true, true, false);
            //Cursor.Current = Cursors.WaitCursor;
            //Application.DoEvents();

            grd_List.DataSource = null;
            grd_List_Log.DataSource = null;
            _tbl.Clear();
            
            Application.DoEvents();
           
            //=====
            SqlDataReader dr_1 = null, dr_2 = null;

            dr_1 = f_web_user_log.get_Web_Company_Kakao();

            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                   
                    sCompany_Name = dr_1["USER_COMPANY"].ToString().Trim();
                    sCust_Type = "Customer";   
                    
                    //=====
                    main_Display_DataSet(sCompany_Name, sCust_Type);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            //=====
            //Cursor.Current = Cursors.Default; Application.DoEvents();
            SplashScreenManager.CloseForm(false);
        }

        private void main_Display_DataSet(string sArg_Company_Name, string sArg_PTN_Type)
        {
            string sToday, sYear, sMonth, sMonth_Temp, sColumn_Name, sLogin_Date, sForman_IP;          

            sToday = DateTime.Today.ToString("yyyy-MM-dd");
            sYear = sToday.Substring(0, 4);
            sMonth = sToday.Substring(5, 2);

            //=====
            if (chk_Forman_IP.Checked == true)
                sForman_IP = "N";
            else
                sForman_IP = "Y";

            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["company_name"] = sArg_Company_Name;                     
            dt_row["ptn_type"] = sArg_PTN_Type;

            //=====
            SqlDataReader dr_1 = null;            
           
            for (int i = 2019; i <= int.Parse(sYear); i++)
            {
                for (int j = 1; j <= 12; j++)
                {
                    if (int.Parse(sYear) == i && int.Parse(sMonth) < j)
                    {
                        j = 13;
                    }
                    else
                    {
                        if (j < 10)
                            sMonth_Temp = "0" + j.ToString();
                        else
                            sMonth_Temp = j.ToString();

                        sColumn_Name = i.ToString() + sMonth_Temp;
                        sLogin_Date = i.ToString() + "-" + sMonth_Temp;

                        dr_1 = f_web_user_log.get_Web_User_Log_Kakao(sArg_Company_Name, sLogin_Date, sForman_IP);
                        if (dr_1.HasRows)
                        {
                            dr_1.Read();

                            if (dr_1["DATA_COUNT"].ToString().Trim() != "0")
                                dt_row[sColumn_Name] = dr_1["DATA_COUNT"].ToString().Trim();
                        }
                        dr_1.Close();
                    }
                }
            }
           
            _tbl.Rows.Add(dt_row);
        
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq, sCompany_Name, sMonth_Data, sField_Name, sForman_IP;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            //=====
            if (chk_Forman_IP.Checked == true)
                sForman_IP = "N";
            else
                sForman_IP = "Y";

            if (iRowHandle >= 0)
            {
                //=====

                if (sField_Name != "company_name" && sField_Name != "ptn_type")
                {
                    sCompany_Name = grd_List_View.GetRowCellValue(iRowHandle, "company_name").ToString();
                    sMonth_Data = sField_Name.Substring(0, 4) + "-" + sField_Name.Substring(4, 2);

                    //===== Log Data 가져오기
                    SqlDataReader dr_1 = null;

                    //Common.grid_Clear(grd_List_Log, _tbl_Log);
                    grd_List_Log.DataSource = null;
                    _tbl_Log.Clear();

                    int i = 1;
                    dr_1 = f_web_user_log.get_Web_User_Log_List_Kakao(sCompany_Name, sMonth_Data, sForman_IP);

                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                            //=====
                            DataRow dt_row = null;
                            dt_row = _tbl_Log.NewRow();

                            sSeq = (i++).ToString();
                            dt_row["seq"] = Int32.Parse(sSeq).ToString("00");
                            dt_row["user_id"] = dr_1["user_id"].ToString();
                            dt_row["user_company"] = dr_1["user_company"].ToString();
                            dt_row["hbl_no"] = dr_1["hbl_no"].ToString();
                            dt_row["ip_address"] = dr_1["ip_address"].ToString();
                            dt_row["login_date"] = dr_1["login_date"].ToString();
                            
                            _tbl_Log.Rows.Add(dt_row);

                        }
                    }
                    dr_1.Close();

                    grd_List_Log.DataSource = _tbl_Log;
                    grd_List_Log_View.RefreshData();
                    grd_List_Log.RefreshDataSource();

                    grd_List_Log_View.FocusedRowHandle = 0;

                }

            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void chk_Forman_IP_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            grd_List.DataSource = null;
            grd_List_Log.DataSource = null;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Make_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "FMOLS_Kakao_Log" + DateTime.Now.ToString("_yyyymmdd_hhmmss");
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
    }
}