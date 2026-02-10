using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;
using DevExpress.XtraCharts;

using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.Form;

namespace OMS.Form
{
    public partial class frmDashBoard_3 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable _tbl_Misu_SUM = new DataTable();
        DataTable _tbl_Misu_Kil = new DataTable();

        //=====
        Point PanelMouseDownLocation;
        Point PanelMouseDownLocation_1;
        Point PanelMouseDownLocation_2;

        //=====
        string sSearch_Misu_Graph_Month = "3";

        public frmDashBoard_3()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();

            grd_Misu_SUM.DataSource = CreateTable_Misu_SUM();

            grd_List_1.DataSource = CreateTable_Kil_Misu();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("tax_no", typeof(string));
            _tbl.Columns.Add("tax_seq", typeof(string));
            _tbl.Columns.Add("tax_date", typeof(string));
            _tbl.Columns.Add("misu_amount", typeof(string));
            _tbl.Columns.Add("misu_contents", typeof(string));
            _tbl.Columns.Add("status", typeof(string));
            _tbl.Columns.Add("sales_id", typeof(string));
            _tbl.Columns.Add("sales_name", typeof(string));
            _tbl.Columns.Add("r_confirm", typeof(string));
            _tbl.Columns.Add("deposit_date", typeof(string));

            return _tbl;
        }

        private DataTable CreateTable_Misu_SUM()
        {
            //=====
            _tbl_Misu_SUM.Columns.Add("misu_type", typeof(string));
            _tbl_Misu_SUM.Columns.Add("misu_cnt", typeof(double));
            _tbl_Misu_SUM.Columns.Add("misu_amount", typeof(double));
            _tbl_Misu_SUM.Columns.Add("misu_bar", typeof(double));

            return _tbl_Misu_SUM;
        }

        private DataTable CreateTable_Kil_Misu()
        {
            //=====
            _tbl_Misu_Kil.Columns.Add("misu_name", typeof(string));
            _tbl_Misu_Kil.Columns.Add("misu_amount", typeof(double));

            return _tbl_Misu_Kil;
        }

        private void frmDashBoard_3_Load(object sender, EventArgs e)
        {
            //=====
            txt_Sales_ID.Text = Common.comVarUserID;
            txt_Sales_Name.Text = Common.comVarUser_K_Name;

            if (Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserDEPT == "관리팀")
            {
                chk_ALL_Misu.Enabled = true;
                chk_ALL_Display.Enabled = true;
            }

            if (Common.comVarUserDEPT == "전산팀")
            {
                chk_ALL_Misu.Enabled = true;
                chk_ALL_Display.Enabled = true;

                cmd_Misu_Cal.Visible = true;
                cmd_3Month.Visible = true;
                dtm_Date1.Visible = true;
                dtm_Date2.Visible = true;
                lbl_Count.Visible = true;
                lbl_t.Visible = true;
                lbl_Total_Count.Visible = true;

                labelControl45.Visible = true;
                lbl_Misu_Comp_Count.Visible = true;
            }
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sCust_ID, sCust_Name, sTax_No, sTax_Seq, sTax_Date, sMisu_Amount, Misu_Contents, sStatus, sSales_ID, sSales_Name, sR_Confirm;
            string sStatus_1, sR_Confirm_1, sDeposit_Date, sCheck_Display;
            string sSalesMan_ID;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            Common.grid_Clear(grd_Misu_SUM, _tbl_Misu_SUM);

            //=====
            pnl_Status_Management.Visible = false;
            pnl_Status_Summary.Visible = false;
            pnl_Misu_Graph.Visible = false;

            //=====
            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            Application.DoEvents();


            if (chk_ALL_Display.Checked == true)
            {
                //===== 관리대상 미수 포함
                sCheck_Display = "N";
            }
            else
            {
                //===== 관리대상 미수 제외
                sCheck_Display = "Y";
            }

            //=====
            if (Common.comVarUserDEPT == "해외영업팀")
            {                                                    
                if (sCheck_Display == "Y")
                    dr_1 = f_om_misu.get_MISU_Join_MISU_Status_Display(" 'NOMI', 'FREE' ");
                else
                    dr_1 = f_om_misu.get_MISU_Join_MISU_Status(" 'NOMI', 'FREE' ");         //===== Sales별 조회
            }
            else
            {
                if (chk_ALL_Misu.Checked == false)
                {
                    if (sCheck_Display == "Y")
                        dr_1 = f_om_misu.get_MISU_Join_MISU_Status_Display("'" + Common.comVarUserID + "'");         //===== Sales별 조회
                    else
                        dr_1 = f_om_misu.get_MISU_Join_MISU_Status("'" + Common.comVarUserID + "'");         //===== Sales별 조회
                }
                else
                {
                    if (sCheck_Display == "Y")
                        dr_1 = f_om_misu.get_MISU_Join_MISU_Status_Display();                                        //===== 전체조회
                    else
                        dr_1 = f_om_misu.get_MISU_Join_MISU_Status();                                        //===== 전체조회
                }
            }

            if (!dr_1.HasRows)
            {
                if (sCheck_Display == "Y")
                    dr_1 = f_om_misu.get_MISU_Join_MISU_Status_1_Display("'" + Common.comVarUser_K_Name + "'");      
                else
                    dr_1 = f_om_misu.get_MISU_Join_MISU_Status_1("'" + Common.comVarUser_K_Name + "'");      
            }

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sStatus = ""; sR_Confirm = "";

                    //=====
                    sCust_ID = dr_1["CUST_ID"].ToString().Trim();
                    sCust_Name = dr_1["CUST_NAME"].ToString().Trim();
                    sTax_No = dr_1["TAX_NO"].ToString().Trim();
                    sTax_Seq = dr_1["TAX_SEQ"].ToString().Trim();
                    sTax_Date = dr_1["TAX_DATE"].ToString().Trim();
                    sMisu_Amount = dr_1["MISU_AMOUNT"].ToString().Trim();
                    Misu_Contents = dr_1["MISU_CONTENTS"].ToString().Trim();

                    //===== 여러건인 경우 고객코드에 등록되어 있는 영업사원 표시
                    if(Misu_Contents.IndexOf("외")>0)
                    {
                        dr_2 = f_co_customer.get_Customer_1(sCust_ID);
                        if (dr_2.HasRows)
                        {
                            dr_2.Read();
                            sSalesMan_ID = dr_2["salesman"].ToString().Trim();                            
                            if(sSalesMan_ID!="")
                            {
                                sSales_ID = sSalesMan_ID;
                                sSales_Name = Sales_Man_Search(sSales_ID);
                            }
                            else
                            {
                                sSales_ID = dr_1["SALES_ID"].ToString().Trim();
                                sSales_Name = dr_1["SALES_NAME"].ToString().Trim();
                            }
                        }                       
                        else
                        {
                            sSales_ID = dr_1["SALES_ID"].ToString().Trim();
                            sSales_Name = dr_1["SALES_NAME"].ToString().Trim();
                        }
                        dr_2.Close();
                    }
                    else
                    {
                        sSales_ID = dr_1["SALES_ID"].ToString().Trim();
                        sSales_Name = dr_1["SALES_NAME"].ToString().Trim();
                    }
                    
                    

                    sStatus = dr_1["STATUS"].ToString().Trim();
                    sR_Confirm = dr_1["R_CONFIRM"].ToString().Trim();

                    sStatus_1 = dr_1["STATUS_1"].ToString().Trim();
                    sR_Confirm_1 = dr_1["R_CONFIRM_1"].ToString().Trim();

                    sDeposit_Date = dr_1["DEPOSIT_DATE"].ToString().Trim();

                    if (sStatus_1 != "") sStatus = sStatus_1;
                    if (sR_Confirm_1 != "") sR_Confirm = sR_Confirm_1;
                    
                    //==
                    display_Grid_DataSet(sCust_ID, sCust_Name, sTax_No, sTax_Seq, sTax_Date, sMisu_Amount, Misu_Contents, sStatus, sSales_ID, sSales_Name, sR_Confirm, sDeposit_Date);

                    Application.DoEvents();
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            if (chk_ALL_Misu.Checked == false)
            {
                grd_List_View.Columns["cust_name"].GroupIndex = 1;
            }
            else
            {
                grd_List_View.Columns["sales_name"].GroupIndex = 1;
            }           
            grd_List_View.Columns["tax_date"].SortOrder = DevExpress.Data.ColumnSortOrder.Ascending;


            //===== Summary 보이기
            if (chk_ALL_Misu.Checked == true)
            {
                pnl_Status_Summary.Location = new Point(494, 183);
                pnl_Status_Summary.Visible = true;

                fun_Summary();
            }

            //=====
            grd_List_View.FocusedRowHandle = 0;

            //=====
            txt_Sales_ID.Focus();
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private string Sales_Man_Search(string sArg_SalesMan_ID)
        {
            string sSalesMan_Name = null;
            SqlDataReader dr_1;
            //=====
            dr_1 = f_co_user.get_USER_SALESMAN(sArg_SalesMan_ID);

            //=====
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sSalesMan_Name = dr_1["USER_KNAME"].ToString().Trim();
                }
            }
            else
            {
                sSalesMan_Name = "";
            }
            dr_1.Close();

            return sSalesMan_Name;
        }

        private void display_Grid_DataSet(string sArg_Cust_ID, string sArg_Cust_Name, string sArg_Tax_No, string sArg_Tax_Seq, string sArg_Tax_Date, string sArg_Misu_Amount, 
                                          string sArg_Misu_Contents, string sArg_Status, string sArg_Sales_ID, string sArg_Sales_Name, string sArg_R_Confirm, string sArg_Deposit_Date)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["cust_id"] = sArg_Cust_ID;
            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["tax_no"] = sArg_Tax_No;
            dt_row["tax_seq"] = sArg_Tax_Seq;
            dt_row["tax_date"] = Common.convert_8_DateTime(sArg_Tax_Date);

            dt_row["misu_amount"] = Common.convert_Number_Format(sArg_Misu_Amount);
            dt_row["misu_contents"] = sArg_Misu_Contents;
            dt_row["status"] = sArg_Status;
            dt_row["sales_id"] = sArg_Sales_ID;
            dt_row["sales_name"] = sArg_Sales_Name;
            dt_row["r_confirm"] = sArg_R_Confirm;

            if (sArg_Deposit_Date.Length == 8)
                dt_row["deposit_date"] = Common.convert_8_DateTime(sArg_Deposit_Date);
            else
                dt_row["deposit_date"] = sArg_Deposit_Date;           
           
            _tbl.Rows.Add(dt_row);
        }

        private void  fun_Summary()
        {
            //=====
            int iRowHandle;
            int iMisu_정상 = 0, iMisu_이월 = 0, iMisu_악성 = 0, iMisu_확인 = 0, iMisu_대기 = 0, iMisu_관리대상 = 0;
            string sStatus, sMisu_Amount, sMisu_정상_Amount = "0", sMisu_이월_Amount = "0", sMisu_악성_Amount = "0", sMisu_확인_Amount = "0", sMisu_대기_Amount = "0", sMisu_관리대상_Amount = "0";

            //=====
            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                iRowHandle = grd_List_View.GetRowHandle(i);

                sMisu_Amount = grd_List_View.GetRowCellValue(iRowHandle, "misu_amount").ToString().Trim();
                sStatus = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString().Trim();

                if (sStatus == "정상미수") { iMisu_정상++; sMisu_정상_Amount = (double.Parse(sMisu_정상_Amount) + double.Parse(sMisu_Amount)).ToString(); };
                if (sStatus == "악성미수") { iMisu_악성++; sMisu_악성_Amount = (double.Parse(sMisu_악성_Amount) + double.Parse(sMisu_Amount)).ToString(); };
                if (sStatus == "관리대상미수") { iMisu_관리대상++; sMisu_관리대상_Amount = (double.Parse(sMisu_관리대상_Amount) + double.Parse(sMisu_Amount)).ToString(); };
                if (sStatus == "다음달이월") { iMisu_이월++; sMisu_이월_Amount = (double.Parse(sMisu_이월_Amount) + double.Parse(sMisu_Amount)).ToString(); };
                if (sStatus == "고객확인") { iMisu_확인++; sMisu_확인_Amount = (double.Parse(sMisu_확인_Amount) + double.Parse(sMisu_Amount)).ToString(); };
                if (sStatus == "입금대기") { iMisu_대기++; sMisu_대기_Amount = (double.Parse(sMisu_대기_Amount) + double.Parse(sMisu_Amount)).ToString(); };
            }

            //=====
            if (double.Parse(sMisu_정상_Amount) > (double.Parse(sMisu_악성_Amount)))
                repositoryItemProgressBar4.Maximum = int.Parse(sMisu_정상_Amount) + 100000000;
            else
                repositoryItemProgressBar4.Maximum = int.Parse(sMisu_악성_Amount) + 100000000;

            //=====
            grd_Misu_SUM_View.AddNewRow();
            iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "정상미수");
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_정상.ToString("#,##0"));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_정상_Amount));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_bar"], double.Parse(sMisu_정상_Amount));

            grd_Misu_SUM_View.AddNewRow();
            iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "악성미수");
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_악성.ToString("#,##0"));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_악성_Amount));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_bar"], double.Parse(sMisu_악성_Amount));

            if (chk_ALL_Display.Checked == true)
            {
                grd_Misu_SUM_View.AddNewRow();
                iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
                grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "관리대상미수");
                grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_관리대상.ToString("#,##0"));
                grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_관리대상_Amount));
                grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_bar"], double.Parse(sMisu_관리대상_Amount));
            }

            grd_Misu_SUM_View.AddNewRow();
            iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "다음달이월");
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_이월.ToString("#,##0"));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_이월_Amount));

            grd_Misu_SUM_View.AddNewRow();
            iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "고객확인");
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_확인.ToString("#,##0"));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_확인_Amount));

            grd_Misu_SUM_View.AddNewRow();
            iRowHandle = grd_Misu_SUM_View.GetRowHandle(grd_Misu_SUM_View.DataRowCount);
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_type"], "입금대기");
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_cnt"], iMisu_대기.ToString("#,##0"));
            grd_Misu_SUM_View.SetRowCellValue(iRowHandle, grd_Misu_SUM_View.Columns["misu_amount"], double.Parse(sMisu_대기_Amount));

        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK;

            //=====
            sCHK = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status");

            if (e.Column.FieldName == "status")
            {
                if (sCHK == "악성미수")
                {
                    e.Appearance.BackColor = Color.Red;
                    e.Appearance.ForeColor = Color.White;
                }

                if (sCHK == "다음달이월")
                {
                    e.Appearance.BackColor = Color.Violet;
                    e.Appearance.ForeColor = System.Drawing.Color.FromArgb(32, 32, 32);
                }

                if (sCHK == "입금대기")
                {
                    e.Appearance.BackColor = Color.Yellow;
                    e.Appearance.ForeColor = System.Drawing.Color.FromArgb(32, 32, 32);
                }

                if (sCHK == "정상미수")
                {
                    e.Appearance.BackColor = Color.White;
                    e.Appearance.ForeColor = System.Drawing.Color.FromArgb(32, 32, 32);
                }

                if (sCHK == "고객확인")
                {
                    e.Appearance.BackColor = Color.Silver;
                    e.Appearance.ForeColor = System.Drawing.Color.FromArgb(32, 32, 32);
                }

                if (sCHK == "관리대상미수")
                {
                    e.Appearance.BackColor = Color.Orange;
                    e.Appearance.ForeColor = System.Drawing.Color.FromArgb(32, 32, 32);
                }
            }
        }

        private void cmd_Misu_Cal_Click(object sender, EventArgs e)
        {
            //=====
            int iRow_Count = 0, iKil_Misu_Count = 0;
            string sDate_1, sDate_2, sTax_No, sTax_Seq, sTax_Date, sTax_Amount, sResult;
            string sCust_ID, sCust_Name, sMisu_Contents, sSales_ID, sSales_Name, sDiff_Day, sStatus, sApply_Day, sImsi_Data, sDisplay;
            string sMisu_Day_Temp = "";
            DateTime dDayTemp;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            sDate_1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate_2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate_1 == "" || sDate_2 == "")
            {
                XtraMessageBox.Show("날짜 에러");
                return;
            }

            //=====
            dr_1 = f_co_common.get_De_Wi_Body_Misu(sDate_1, sDate_2, "12002");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iRow_Count++;
                }
            }
            dr_1.Close();
            lbl_Total_Count.Text = iRow_Count.ToString("#,##0");

            //=====
            iRow_Count = 0;

            dr_1 = f_co_common.get_De_Wi_Body_Misu(sDate_1, sDate_2, "12002");
            if (dr_1.HasRows)
            {
                //===== 모든 미수 Data 지우고
                sResult = f_om_misu.delete_MISU();

                //=====
                while (dr_1.Read())
                {
                    //===== 
                    sTax_No = dr_1["REF_NO"].ToString().Trim();
                    sTax_Seq = dr_1["REF_SEQ"].ToString().Trim();
                    sTax_Date = dr_1["ISS_DATE"].ToString().Trim();
                    sCust_ID = dr_1["CUST_ID"].ToString().Trim();
                    sCust_Name = dr_1["CUST_NAME"].ToString().Trim();
                    sMisu_Contents = dr_1["ACC_DESC"].ToString().Trim();
                    sTax_Amount = dr_1["BAL_KRW"].ToString().Trim();
                    sSales_ID = dr_1["SALES_ID"].ToString().Trim();

                    //===== 미수 Table 에 Data Insert
                    sApply_Day = "2"; //===== 기본 2달 설정

                    sSales_Name = Common.get_Table_Field_Name_String("F_CO_USER", "USER_ID", sSales_ID, "USER_KNAME");

                    //===== 미수 기간이 설정된 고객은 설정된 미수 기간 가져오기
                    sImsi_Data = Common.get_Table_Field_Name_String("F_CO_CUSTOMER", "CUST_ID", sCust_ID, "APP_DAY");
                    if (sImsi_Data != "") 
                    {
                        if (int.Parse(sImsi_Data)<=30)
                            sApply_Day = "1";
                        else if (int.Parse(sImsi_Data)<=60)
                            sApply_Day = "2";
                        else if (int.Parse(sImsi_Data) <= 90)
                            sApply_Day = "3";
                        else
                            sApply_Day = "4";
                    }
                    
                    //===== 미수 기간에 따라 미수 형태 설정
                    dDayTemp = Convert.ToDateTime(sTax_Date.Substring(0, 4) + "-" + sTax_Date.Substring(4, 2) + "-" + sTax_Date.Substring(6, 2));
                    sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                    sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                    //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                    sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                    if (int.Parse(sDiff_Day) > 1)
                        sStatus = "악성미수";
                    else
                        sStatus = "정상미수";

                    //===== 해외영업팀 'NOMI', 'FREE' 건은 업무팀 당당자로 변환해서 저장
                    if (sSales_ID == "NOMI" || sSales_ID == "FREE")
                    {
                        dr_2 = f_co_common.get_TAX_Main_1(sTax_No);
                        if (dr_2.HasRows)
                        {
                            dr_2.Read();
                            sSales_Name = dr_2["CS_PIC"].ToString().Trim();
                        }
                        dr_2.Close();
                    }

                    //===== 관리대상미수 추가
                    dr_2 = f_om_misu_status.get_MISU_Status(sCust_ID, sTax_No, sTax_Seq);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        if (dr_2["status_1"].ToString().Trim() == "관리대상미수")
                        {
                            sStatus = "관리대상미수";
                            sDisplay = "N";
                        }
                        else
                            sDisplay = "Y";
                    }
                    else
                    {
                        sDisplay = "Y";
                    }
                    dr_2.Close();

                    sResult = f_om_misu.save_MISU_Display(sCust_ID, sCust_Name, sTax_No, sTax_Seq, sTax_Date, sTax_Amount, sMisu_Contents, sStatus, sSales_ID, sSales_Name, "", sDisplay);
                    Application.DoEvents();

                    //=====
                    iRow_Count++;
                    lbl_Count.Text = iRow_Count.ToString("#,##0"); Application.DoEvents();
                }
            }
            dr_1.Close();

            Application.DoEvents();

            //===== 악성 미수 업체 갯수 집계
            dr_1 = f_om_misu.get_MISU_GroupBy_Status("악성미수");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iKil_Misu_Count++;
                }
            }
            dr_1.Close();
            lbl_Misu_Comp_Count.Text = iKil_Misu_Count.ToString("#,##0");

            //=====
            XtraMessageBox.Show("집계완료");
        }

        private void cmd_3Month_Click(object sender, EventArgs e)
        {
            //=====
            string sDate_1, sImsi_Date, sMonth, sYYYY;
            DateTime dValue;

            //=====
            sYYYY = Common.comVarUserDate.Substring(0, 4);
            sMonth = Common.comVarUserDate.Substring(4, 2);
            switch (sMonth)
            {
                case "01": { sImsi_Date = (int.Parse(sYYYY) - 1).ToString() + "1231"; break; }
                case "02": { sImsi_Date = sYYYY + "0131"; break; }
                case "03": { sImsi_Date = sYYYY + "0228"; break; }
                case "04": { sImsi_Date = sYYYY + "0331"; break; }
                case "05": { sImsi_Date = sYYYY + "0430"; break; }
                case "06": { sImsi_Date = sYYYY + "0531"; break; }
                case "07": { sImsi_Date = sYYYY + "0630"; break; }
                case "08": { sImsi_Date = sYYYY + "0731"; break; }
                case "09": { sImsi_Date = sYYYY + "0831"; break; }
                case "10": { sImsi_Date = sYYYY + "0930"; break; }
                case "11": { sImsi_Date = sYYYY + "1031"; break; }
                case "12": { sImsi_Date = sYYYY + "1130"; break; }

                default: { sImsi_Date = ""; break; }
            }

            dValue = new DateTime(int.Parse(sImsi_Date.Substring(0, 4)), int.Parse(sImsi_Date.Substring(4, 2)), int.Parse(sImsi_Date.Substring(6, 2)));
            sDate_1 = "20170701";

            dtm_Date1.Text = sDate_1;
            dtm_Date2.Text = sImsi_Date;
        }

        private void chk_ALL_Misu_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            if (chk_ALL_Misu.Checked == true)
            {
                txt_Sales_ID.Text = "";
                txt_Sales_Name.Text = "";
            }
            else
            {
                txt_Sales_ID.Text = Common.comVarUserID;
                txt_Sales_Name.Text = Common.comVarUser_K_Name;
            }
        }

        private void cmd_G_Close_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.CollapseAllGroups();
        }

        private void cmd_G_Open_Click(object sender, EventArgs e)
        {
            //=====
            grd_List_View.ExpandAllGroups();
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sTax_No = "", sTax_Seq = "", sField_Name = "", sCust_ID = "", sCust_Name = "", sMisu_Amount = "", sR_Confirm = "", sStatus = "", sDeposit_Date = "";

            //=====
            txt_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            txt_Tax_No.Text = "";
            txt_Tax_Seq.Text = "";
            txt_Misu_Amount.Text = "";
            txt_Misu_Sliver.Text = "";
            deposit_Date.Text = "";

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            //=====
            if (iRowHandle >= 0)
            {
                sField_Name = grd_List_View.FocusedColumn.FieldName;

                if (sField_Name == "status")
                {
                    //=====
                    sCust_ID = grd_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString().Trim();
                    sCust_Name = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();
                    sTax_No = grd_List_View.GetRowCellValue(iRowHandle, "tax_no").ToString().Trim();
                    sTax_Seq = grd_List_View.GetRowCellValue(iRowHandle, "tax_seq").ToString().Trim();
                    sMisu_Amount = grd_List_View.GetRowCellValue(iRowHandle, "misu_amount").ToString().Trim();
                    sStatus = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString().Trim();
                    sR_Confirm = grd_List_View.GetRowCellValue(iRowHandle, "r_confirm").ToString().Trim();
                    sDeposit_Date = grd_List_View.GetRowCellValue(iRowHandle, "deposit_date").ToString().Trim();

                    //=====
                    txt_Cust_ID.Text = sCust_ID;
                    txt_Cust_Name.Text = sCust_Name;
                    txt_Tax_No.Text = sTax_No;
                    txt_Tax_Seq.Text = sTax_Seq;
                    txt_Misu_Amount.Text = sMisu_Amount;
                    txt_Misu_Sliver.Text = sR_Confirm;
                    deposit_Date.Text = sDeposit_Date;

                    if (sStatus == "정상미수") rad_Misu_White.Checked = true;
                    if (sStatus == "악성미수") rad_Misu_Red.Checked = true;
                    if (sStatus == "다음달이월") rad_Misu_Violet.Checked = true;
                    if (sStatus == "고객확인") rad_Misu_Sliver.Checked = true;
                    if (sStatus == "입금대기") rad_Misu_Yellow.Checked = true;
                    if (sStatus == "관리대상미수") rad_Misu_Orange.Checked = true;

                    //===== 정상미수/악성미수/입금대기는 시스템에서만 자동으로 설정 가능 (사용자 변경 불가)
                    rad_Misu_White.Enabled = false; 
                    rad_Misu_Red.Enabled = false;
                    rad_Misu_Yellow.Enabled = false;

                    //===== 고객확인/입금일은 영업부/관리부 모두 설정 가능
                    rad_Misu_Sliver.Enabled = true;
                    txt_Misu_Sliver.Enabled = true;
                    lbl_Deposit_Date.Enabled = true;
                    deposit_Date.Enabled = true;
                    

                    //=====
                    if (Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀")
                    {
                        rad_Misu_Violet.Enabled = true;
                        rad_Misu_Orange.Enabled = true;
                        rad_Misu_Reset.Enabled = true;
                       
                        pnl_Status_Management.Location = new Point(328, 183);
                        pnl_Status_Management.Visible = true;
                    }
                    else
                    {
                        rad_Misu_Violet.Enabled = false;                        
                     
                        pnl_Status_Management.Location = new Point(328, 183);
                        pnl_Status_Management.Visible = true;

                        txt_Misu_Sliver.Focus();
                    }
                }

                if (sField_Name == "cust_id" || sField_Name == "cust_name")
                {
                    //=====
                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    sCust_ID = grd_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString().Trim();

                    frmCustomer _frm = new frmCustomer();
                    _frm.MdiParent = this.MdiParent;
                    _frm.txt_Customer_ID.Text = sCust_ID;
                    _frm.Show();
                    _frm.cmdSearch_Click(null, null);

                    Cursor.Current = Cursors.Default; Application.DoEvents();
                }
            }
        }

        private void pnl_Status_Management_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Status_Management_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Status_Management.Left += e.X - PanelMouseDownLocation.X;
                pnl_Status_Management.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_P_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Status_Management.Visible = false;
        }

        private void cmd_P_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sInsert_Update, sStatus, sdeposit_Date;

            //=====
            SqlDataReader dr_1;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            dr_1 = f_om_misu_status.get_MISU_Status(txt_Cust_ID.Text, txt_Tax_No.Text, txt_Tax_Seq.Text);
            if (dr_1.HasRows)
                sInsert_Update = "UPDATE";
            else
                sInsert_Update = "INSERT";

            dr_1.Close();

            //===== 입금일 
            sdeposit_Date = deposit_Date.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            sStatus = "";

            if (rad_Misu_White.Checked == true) sStatus = "정상미수";
            if (rad_Misu_Violet.Checked == true) sStatus = "다음달이월";
            if (rad_Misu_Red.Checked == true) sStatus = "악성미수";
            if (rad_Misu_Yellow.Checked == true)  sStatus = "입금대기";
            if (rad_Misu_Orange.Checked == true) sStatus = "관리대상미수";
            if (rad_Misu_Reset.Checked == true) sStatus = "초기화";
            if (rad_Misu_Sliver.Checked == true)
            {
                if (sdeposit_Date.Length == 8)
                    sStatus = "입금대기";
                else
                    sStatus = "고객확인";
            }
            

            //=====
            if (sStatus == "초기화")
            {
                //===== Status 삭제
                sResult = f_om_misu_status.delete_MISU(txt_Cust_ID.Text, txt_Tax_No.Text, txt_Tax_Seq.Text);

                //===== 미수 보이도록 설정
                sResult = f_om_misu.update_MISU_Display("Y", txt_Tax_No.Text, txt_Tax_Seq.Text);
            }
            else
            {
                if (sInsert_Update == "INSERT")
                {
                    sResult = f_om_misu_status.save_MISU_Status(txt_Cust_ID.Text, txt_Tax_No.Text, txt_Tax_Seq.Text, sStatus, txt_Misu_Sliver.Text.Trim(), sdeposit_Date);

                    if (sStatus == "관리대상미수")
                        sResult = f_om_misu.update_MISU_Display("N", txt_Tax_No.Text, txt_Tax_Seq.Text);
                    else
                        sResult = f_om_misu.update_MISU_Display("Y", txt_Tax_No.Text, txt_Tax_Seq.Text);

                }
                else
                {
                    sResult = f_om_misu_status.update_MISU_Status(txt_Cust_ID.Text, txt_Tax_No.Text, txt_Tax_Seq.Text, sStatus, txt_Misu_Sliver.Text.Trim(), sdeposit_Date);

                    if (sStatus == "관리대상미수")
                        sResult = f_om_misu.update_MISU_Display("N", txt_Tax_No.Text, txt_Tax_Seq.Text);
                    else
                        sResult = f_om_misu.update_MISU_Display("Y", txt_Tax_No.Text, txt_Tax_Seq.Text);
                }
            }
            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_S_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Status_Summary.Visible = false;
        }

        private void pnl_Status_Summary_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation_1 = e.Location;
        }

        private void pnl_Status_Summary_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Status_Summary.Left += e.X - PanelMouseDownLocation_1.X;
                pnl_Status_Summary.Top += e.Y - PanelMouseDownLocation_1.Y;
            }
        }

        private void grd_Misu_SUM_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "misu_amount")
            {
                sTemp = Common.convert_Number_Format(e.DisplayText.Trim());
                if (sTemp != "") e.DisplayText = sTemp;
            }
        }

        private void grd_Misu_SUM_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK;

            //=====
            sCHK = grd_Misu_SUM_View.GetRowCellDisplayText(e.RowHandle, "misu_type");

            if (sCHK == "정상미수")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.White;
                    e.Appearance.ForeColor = Color.Black;
                }
            }

            if (sCHK == "악성미수")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.Red;
                    e.Appearance.ForeColor = Color.White;
                }
            }

            if (sCHK == "다음달이월")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.Violet;
                    e.Appearance.ForeColor = Color.Black;
                }
            }

            if (sCHK == "고객확인")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.Silver;
                    e.Appearance.ForeColor = Color.Black;
                }
            }

            if (sCHK == "입금대기")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.Yellow;
                    e.Appearance.ForeColor = Color.Black;
                }
            }

            if (sCHK == "관리대상미수")
            {
                if (e.Column.FieldName == "misu_type" || e.Column.FieldName == "misu_cnt" || e.Column.FieldName == "misu_amount")
                {
                    e.Appearance.BackColor = Color.Orange;
                    e.Appearance.ForeColor = Color.Black;
                }
            }

        }

        public void cmd_Misu_Graph_Click_1(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sDate_1, sMisu_Date, sMisu_Nor, sMisu_Kil, sKil_Misu_Count = "0";
            string sCust_ID, sCust_Name, sMisu_Amount;

            //=====
            if (Common.comVarUserID == "SBJ" || Common.comVarUserID == "RKM" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀")
            {   }
            else
            {
                XtraMessageBox.Show("권한이 없습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            Common.grid_Clear(grd_List_1, _tbl_Misu_Kil);

            //=====
            SqlDataReader dr_1;

            //=====
            pnl_Misu_Graph.Location = new Point(10, 10);
            pnl_Misu_Graph.Visible = true;

            //=====
            cht_1.Series.Clear(); Application.DoEvents();
            cht_2.Series.Clear(); Application.DoEvents();

            //===== 미수 업체 그래프 추이
            Series series_0 = new Series("전체미수", ViewType.Line);
            Series series_1 = new Series("정상미수", ViewType.Line);
            Series series_2 = new Series("악성미수", ViewType.Line);
            
            series_0.ArgumentScaleType = ScaleType.Auto; series_0.View.Color = Color.Black;
            series_1.ArgumentScaleType = ScaleType.Auto; series_1.View.Color = Color.FromArgb(0, 192, 0);
            series_2.ArgumentScaleType = ScaleType.Auto; series_2.View.Color = Color.Red;
            
            ((LineSeriesView)series_0.View).MarkerVisibility = DevExpress.Utils.DefaultBoolean.True;
            ((LineSeriesView)series_0.View).LineMarkerOptions.Size = 4;
            ((LineSeriesView)series_0.View).LineStyle.DashStyle = DashStyle.Solid;
            ((LineSeriesView)series_0.View).LineStyle.Thickness = 2;

            ((LineSeriesView)series_1.View).MarkerVisibility = DevExpress.Utils.DefaultBoolean.True;
            ((LineSeriesView)series_1.View).LineMarkerOptions.Size = 4;
            ((LineSeriesView)series_1.View).LineStyle.DashStyle = DashStyle.Solid;
            ((LineSeriesView)series_1.View).LineStyle.Thickness = 2;
            
            ((LineSeriesView)series_2.View).MarkerVisibility = DevExpress.Utils.DefaultBoolean.True;
            ((LineSeriesView)series_2.View).LineMarkerOptions.Size = 4;
            ((LineSeriesView)series_2.View).LineStyle.DashStyle = DashStyle.Solid;
            ((LineSeriesView)series_2.View).LineStyle.Thickness = 2;

            //===== 악성 미수 업체 갯수 추이
            Series cnt_series_1 = new Series("악성업체 수", ViewType.Line);

            cnt_series_1.ArgumentScaleType = ScaleType.Auto; cnt_series_1.View.Color = Color.Red;

            ((LineSeriesView)cnt_series_1.View).MarkerVisibility = DevExpress.Utils.DefaultBoolean.True;
            ((LineSeriesView)cnt_series_1.View).LineMarkerOptions.Size = 4;
            ((LineSeriesView)cnt_series_1.View).LineStyle.DashStyle = DashStyle.Solid;
            ((LineSeriesView)cnt_series_1.View).LineStyle.Thickness = 2;

            //=====
            sDate_1 = "";

            if (sSearch_Misu_Graph_Month == "1") { sDate_1 = Common.p_Be_Af_Day(Common.comVarUserDate, "-31"); }
            if (sSearch_Misu_Graph_Month == "2") { sDate_1 = Common.p_Be_Af_Day(Common.comVarUserDate, "-60"); }
            if (sSearch_Misu_Graph_Month == "3") { sDate_1 = Common.p_Be_Af_Day(Common.comVarUserDate, "-90"); }

            dr_1 = f_om_misu_chui.get_MISU_Chui(sDate_1, Common.comVarUserDate);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //==
                    sMisu_Date = dr_1["MISU_DATE"].ToString().Trim(); sMisu_Date = "d" + sMisu_Date.Substring(4, 4);
                    sMisu_Nor = dr_1["MISU_NOR"].ToString().Trim(); if (sMisu_Nor == "") sMisu_Nor = "0";
                    sMisu_Kil = dr_1["MISU_Kil"].ToString().Trim(); if (sMisu_Kil == "") sMisu_Kil = "0";
                    //sMisu_Fas = dr_1["MISU_FAS"].ToString().Trim(); if (sMisu_Fas == "") sMisu_Fas = "0";
                    //sMisu_Cus = dr_1["MISU_CUS"].ToString().Trim(); if (sMisu_Cus == "") sMisu_Cus = "0";
                    //sMisu_Wat = dr_1["MISU_WAT"].ToString().Trim(); if (sMisu_Wat == "") sMisu_Wat = "0";

                    series_0.Points.Add(new SeriesPoint(sMisu_Date, (double.Parse(sMisu_Nor) + double.Parse(sMisu_Kil)).ToString()));
                    series_1.Points.Add(new SeriesPoint(sMisu_Date, sMisu_Nor));
                    series_2.Points.Add(new SeriesPoint(sMisu_Date, sMisu_Kil)); 

                    //==
                    sKil_Misu_Count = dr_1["KIL_MISU_COUNT"].ToString().Trim(); if (sKil_Misu_Count == "") sKil_Misu_Count = "0";

                    cnt_series_1.Points.Add(new SeriesPoint(sMisu_Date, sKil_Misu_Count)); 
                }
            }
            dr_1.Close();
            txt_Kil_Misu_Count.Text = sKil_Misu_Count;

            //==
            cht_1.Series.Add(series_0);
            cht_1.Series.Add(series_1);
            cht_1.Series.Add(series_2);

            cht_1.Refresh(); Application.DoEvents();

            //==
            cht_2.Series.Add(cnt_series_1);

            cht_2.Refresh(); Application.DoEvents();

            //===== 현재 미수금 업체 현황
            dr_1 = f_om_misu.get_MISU_GroupBy_Status("악성미수");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    sCust_ID = dr_1["CUST_ID"].ToString().Trim();
                    sCust_Name = dr_1["CUST_NAME"].ToString().Trim();
                    sMisu_Amount = dr_1["MISU_AMOUNT"].ToString().Trim();

                    //=====
                    grd_List_1_View.AddNewRow();
                    iRowHandle = grd_List_1_View.GetRowHandle(grd_List_1_View.DataRowCount);
                    grd_List_1_View.SetRowCellValue(iRowHandle, grd_List_1_View.Columns["misu_name"], sCust_Name);
                    grd_List_1_View.SetRowCellValue(iRowHandle, grd_List_1_View.Columns["misu_amount"], double.Parse(sMisu_Amount));
                }
            }
            dr_1.Close();
            grd_List_1_View.RefreshData();
            grd_List_1.RefreshDataSource();
            grd_List_1_View.FocusedRowHandle = 0;
        }

        private void cmd_Graph_Quit_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Misu_Graph.Visible = false;
        }

        private void pnl_Misu_Graph_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation_2 = e.Location;
        }

        private void pnl_Misu_Graph_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Misu_Graph.Left += e.X - PanelMouseDownLocation_2.X;
                pnl_Misu_Graph.Top += e.Y - PanelMouseDownLocation_2.Y;
            }
        }

        private void radioButton1_Click(object sender, EventArgs e)
        {
            //=====
            cmd_Misu_Graph_Click_1(null, null);
        }

        private void cmd_1_Month_Click(object sender, EventArgs e)
        {
            //=====
            sSearch_Misu_Graph_Month = "1";

            cmd_Misu_Graph_Click_1(null, null);
        }

        private void cmd_2_Month_Click(object sender, EventArgs e)
        {
            //=====
            sSearch_Misu_Graph_Month = "2";

            cmd_Misu_Graph_Click_1(null, null);
        }

        private void cmd_3_Month_Click(object sender, EventArgs e)
        {
            //=====
            sSearch_Misu_Graph_Month = "3";

            cmd_Misu_Graph_Click_1(null, null);
        }

        private void grd_List_1_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "misu_amount")
            {
                sTemp = Common.convert_Number_Format(e.DisplayText.Trim());
                if (sTemp != "") e.DisplayText = sTemp;
            }
        }

        private void deposit_Date_Leave(object sender, EventArgs e)
        {
            //=====
            if (deposit_Date.Text != "")
            {
                if (deposit_Date.Text.Substring(0, 1) == "0" || deposit_Date.Text.Substring(0, 1) == "_") deposit_Date.EditValue = null;
            }
        }

        private void rad_Misu_Violet_Click(object sender, EventArgs e)
        {
            txt_Misu_Sliver.Enabled = false;
            deposit_Date.Enabled = false;

            txt_Misu_Sliver.Text = "";
            deposit_Date.Text = "";
        }

        private void rad_Misu_Sliver_Click(object sender, EventArgs e)
        {
            txt_Misu_Sliver.Enabled = true;
            deposit_Date.Enabled = true;
        }

        

        




    }
}