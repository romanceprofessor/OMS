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
using DevExpress.XtraSplashScreen;

namespace OMS.Form
{
    public partial class frmLiquidation_Status_1 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();

        //=====
        Point PanelMouseDownLocation;

        public frmLiquidation_Status_1()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("contract_date", typeof(string));
            _tbl.Columns.Add("logis_ok", typeof(string));
            _tbl.Columns.Add("sales_man_name", typeof(string));
            _tbl.Columns.Add("curr", typeof(string));
            _tbl.Columns.Add("payment", typeof(string));
            _tbl.Columns.Add("deposit", typeof(string));
            _tbl.Columns.Add("receivable", typeof(string));
            _tbl.Columns.Add("as_fee", typeof(string));
            _tbl.Columns.Add("2020_m1", typeof(string));
            _tbl.Columns.Add("2020_m2", typeof(string));
            _tbl.Columns.Add("2020_m3", typeof(string));
            _tbl.Columns.Add("2020_m4", typeof(string));
            _tbl.Columns.Add("2020_m5", typeof(string));
            _tbl.Columns.Add("2020_m6", typeof(string));
            _tbl.Columns.Add("2020_m7", typeof(string));
            _tbl.Columns.Add("2020_m8", typeof(string));
            _tbl.Columns.Add("2020_m9", typeof(string));
            _tbl.Columns.Add("2020_m10", typeof(string));
            _tbl.Columns.Add("2020_m11", typeof(string));
            _tbl.Columns.Add("2020_m12", typeof(string));

            _tbl.Columns.Add("2021_m1", typeof(string));
            _tbl.Columns.Add("2021_m2", typeof(string));
            _tbl.Columns.Add("2021_m3", typeof(string));
            _tbl.Columns.Add("2021_m4", typeof(string));
            _tbl.Columns.Add("2021_m5", typeof(string));
            _tbl.Columns.Add("2021_m6", typeof(string));
            _tbl.Columns.Add("2021_m7", typeof(string));
            _tbl.Columns.Add("2021_m8", typeof(string));
            _tbl.Columns.Add("2021_m9", typeof(string));
            _tbl.Columns.Add("2021_m10", typeof(string));
            _tbl.Columns.Add("2021_m11", typeof(string));
            _tbl.Columns.Add("2021_m12", typeof(string));
            
            return _tbl;
        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int i_Row_Count = 0;
            string sSeq, sCust_Name, sSales_Man_Name;
            string sMaintenance_Start, sAS_Fee;
            string sContract_Date, sCurr, sPayment, sDeposit, sReceivable, sLogis_OK;

            string sAS_Year, sMaintenance_Month, sStatus;
            string s2020_M1, s2020_M2, s2020_M3, s2020_M4, s2020_M5, s2020_M6, s2020_M7, s2020_M8, s2020_M9, s2020_M10, s2020_M11, s2020_M12;
            string s2021_M1, s2021_M2, s2021_M3, s2021_M4, s2021_M5, s2021_M6, s2021_M7, s2021_M8, s2021_M9, s2021_M10, s2021_M11, s2021_M12;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            txt_Cust_Name_1.Text = "";
            txt_Contract_Date.Text = ""; txt_Sales_Name.Text = ""; txt_Contract_Amount.Text = ""; txt_Contract_Deposit.Text = ""; txt_Contract_Misu.Text = ""; mom_Deposit_Status.Text = "";
            txt_AS_Amount.Text = ""; mem_AS_Status.Text = ""; mem_Remark.Text = "";
            txt_PIC_Name.Text = ""; txt_PIC_Email.Text = ""; txt_PIC_Tel.Text = "";

            //=====
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            if (cbo_Sales_Man_Name.Text.Trim() == "ALL") 
                dr_1 = f_lq_dev_status.get_Liquidation_Status();
            else
                dr_1 = f_lq_dev_status.get_Liquidation_Status(cbo_Sales_Man_Name.Text.Trim());

            if (dr_1.HasRows)
            {
                //=====
                while (dr_1.Read())
                {
                    //=====
                    s2020_M1 = ""; s2020_M2 = ""; s2020_M3 = ""; s2020_M4 = ""; s2020_M5 = ""; s2020_M6 = ""; s2020_M7 = ""; s2020_M8 = ""; s2020_M9 = ""; s2020_M10 = ""; s2020_M11 = ""; s2020_M12 = "";
                    s2021_M1 = ""; s2021_M2 = ""; s2021_M3 = ""; s2021_M4 = ""; s2021_M5 = ""; s2021_M6 = ""; s2021_M7 = ""; s2021_M8 = ""; s2021_M9 = ""; s2021_M10 = ""; s2021_M11 = ""; s2021_M12 = "";

                    //=====
                    sSeq = dr_1["seq"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sMaintenance_Start = dr_1["MAINTENANCE_START"].ToString().Trim();
                    
                    sContract_Date = dr_1["CONTRACT_DATE"].ToString().Trim();
                    if (sContract_Date.Length == 6)
                        sContract_Date = sContract_Date.Substring(0, 4) + "-" + sContract_Date.Substring(4, 2);

                    sCurr = dr_1["CURR"].ToString().Trim();
                    sPayment = dr_1["PAYMENT"].ToString().Trim();
                    sDeposit = dr_1["DEPOSIT"].ToString().Trim();
                    sReceivable = dr_1["RECEIVABLE"].ToString().Trim();
                    sLogis_OK = dr_1["LOGIS_OK"].ToString().Trim();
                    sAS_Fee = dr_1["MAINTENANCE_PRICE"].ToString().Trim();
                    sSales_Man_Name = dr_1["sales_man"].ToString().Trim();

                    //===== 2020년 유지보수 상황
                    //sAS_Year = "2020";

                    ////===== A/S 예정
                    //if (sMaintenance_Start != "")
                    //{
                    //    if (int.Parse(sAS_Year + "01") >= int.Parse(sMaintenance_Start)) sAS_M1 = "예정";
                    //    if (int.Parse(sAS_Year + "02") >= int.Parse(sMaintenance_Start)) sAS_M2 = "예정";
                    //    if (int.Parse(sAS_Year + "03") >= int.Parse(sMaintenance_Start)) sAS_M3 = "예정";
                    //    if (int.Parse(sAS_Year + "04") >= int.Parse(sMaintenance_Start)) sAS_M4 = "예정";
                    //    if (int.Parse(sAS_Year + "05") >= int.Parse(sMaintenance_Start)) sAS_M5 = "예정";
                    //    if (int.Parse(sAS_Year + "06") >= int.Parse(sMaintenance_Start)) sAS_M6 = "예정";
                    //    if (int.Parse(sAS_Year + "07") >= int.Parse(sMaintenance_Start)) sAS_M7 = "예정";
                    //    if (int.Parse(sAS_Year + "08") >= int.Parse(sMaintenance_Start)) sAS_M8 = "예정";
                    //    if (int.Parse(sAS_Year + "09") >= int.Parse(sMaintenance_Start)) sAS_M9 = "예정";
                    //    if (int.Parse(sAS_Year + "10") >= int.Parse(sMaintenance_Start)) sAS_M10 = "예정";
                    //    if (int.Parse(sAS_Year + "11") >= int.Parse(sMaintenance_Start)) sAS_M11 = "예정";
                    //    if (int.Parse(sAS_Year + "12") >= int.Parse(sMaintenance_Start)) sAS_M12 = "예정";
                    //}

                    //===== A/S 유지보수료 확인               
                    dr_2 = f_lq_maintenance_price.get_Maintenance_Price(sCust_Name);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {
                            //=====
                            sMaintenance_Month = dr_2["MAINTENANCE_MONTH"].ToString();
                            sStatus = dr_2["STATUS"].ToString();

                            if ((sStatus == "Y") && ("2020" + "01" == sMaintenance_Month)) s2020_M1 = "입금";
                            if ((sStatus == "Y") && ("2020" + "02" == sMaintenance_Month)) s2020_M2 = "입금";
                            if ((sStatus == "Y") && ("2020" + "03" == sMaintenance_Month)) s2020_M3 = "입금";
                            if ((sStatus == "Y") && ("2020" + "04" == sMaintenance_Month)) s2020_M4 = "입금";
                            if ((sStatus == "Y") && ("2020" + "05" == sMaintenance_Month)) s2020_M5 = "입금";
                            if ((sStatus == "Y") && ("2020" + "06" == sMaintenance_Month)) s2020_M6 = "입금";
                            if ((sStatus == "Y") && ("2020" + "07" == sMaintenance_Month)) s2020_M7 = "입금";
                            if ((sStatus == "Y") && ("2020" + "08" == sMaintenance_Month)) s2020_M8 = "입금";
                            if ((sStatus == "Y") && ("2020" + "09" == sMaintenance_Month)) s2020_M9 = "입금";
                            if ((sStatus == "Y") && ("2020" + "10" == sMaintenance_Month)) s2020_M10 = "입금";
                            if ((sStatus == "Y") && ("2020" + "11" == sMaintenance_Month)) s2020_M11 = "입금";
                            if ((sStatus == "Y") && ("2020" + "12" == sMaintenance_Month)) s2020_M12 = "입금";

                            if ((sStatus == "Y") && ("2021" + "01" == sMaintenance_Month)) s2021_M1 = "입금";
                            if ((sStatus == "Y") && ("2021" + "02" == sMaintenance_Month)) s2021_M2 = "입금";
                            if ((sStatus == "Y") && ("2021" + "03" == sMaintenance_Month)) s2021_M3 = "입금";
                            if ((sStatus == "Y") && ("2021" + "04" == sMaintenance_Month)) s2021_M4 = "입금";
                            if ((sStatus == "Y") && ("2021" + "05" == sMaintenance_Month)) s2021_M5 = "입금";
                            if ((sStatus == "Y") && ("2021" + "06" == sMaintenance_Month)) s2021_M6 = "입금";
                            if ((sStatus == "Y") && ("2021" + "07" == sMaintenance_Month)) s2021_M7 = "입금";
                            if ((sStatus == "Y") && ("2021" + "08" == sMaintenance_Month)) s2021_M8 = "입금";
                            if ((sStatus == "Y") && ("2021" + "09" == sMaintenance_Month)) s2021_M9 = "입금";
                            if ((sStatus == "Y") && ("2021" + "10" == sMaintenance_Month)) s2021_M10 = "입금";
                            if ((sStatus == "Y") && ("2021" + "11" == sMaintenance_Month)) s2021_M11 = "입금";
                            if ((sStatus == "Y") && ("2021" + "12" == sMaintenance_Month)) s2021_M12 = "입금";
                        }
                    }
                    dr_2.Close();

                    //==
                    i_Row_Count++;

                    display_Grid(sSeq, i_Row_Count, sCust_Name, sContract_Date, sCurr, sPayment, sDeposit, sReceivable, sAS_Fee,
                                 s2020_M1, s2020_M2, s2020_M3, s2020_M4, s2020_M5, s2020_M6, s2020_M7, s2020_M8, s2020_M9, s2020_M10, s2020_M11, s2020_M12,
                                 s2021_M1, s2021_M2, s2021_M3, s2021_M4, s2021_M5, s2021_M6, s2021_M7, s2021_M8, s2021_M9, s2021_M10, s2021_M11, s2021_M12,
                                 sLogis_OK, sSales_Man_Name);

                    Application.DoEvents();
                }
            }

            //=====
            display_Grid_Add_Blank();
            
            //=====
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            grd_List_View.FocusedRowHandle = i_Row_Count;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Grid(string sArg_Seq, int iArg_Row_Count, string sArg_Cust_Name, string sArg_Contract_Date, string sArg_Curr, string sArg_Payment, string sArg_Deposit, string sArg_Receivable, string sArg_AS_Fee,
                                  string sArg_2020_M1, string sArg_2020_M2, string sArg_2020_M3, string sArg_2020_M4, string sArg_2020_M5, string sArg_2020_M6,
                                  string sArg_2020_M7, string sArg_2020_M8, string sArg_2020_M9, string sArg_2020_M10, string sArg_2020_M11, string sArg_2020_M12,
                                  string sArg_2021_M1, string sArg_2021_M2, string sArg_2021_M3, string sArg_2021_M4, string sArg_2021_M5, string sArg_2021_M6,
                                  string sArg_2021_M7, string sArg_2021_M8, string sArg_2021_M9, string sArg_2021_M10, string sArg_2021_M11, string sArg_2021_M12,
                                  string sArg_Logis_OK, string sArg_Sales_Man_Name)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            if (iArg_Row_Count != 0) dt_row["seq"] = iArg_Row_Count.ToString();

            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["contract_date"] = sArg_Contract_Date;
            dt_row["curr"] = sArg_Curr;
            dt_row["payment"] = Common.convert_Number_Format(sArg_Payment);
            dt_row["deposit"] = Common.convert_Number_Format(sArg_Deposit);
            dt_row["receivable"] = Common.convert_Number_Format(sArg_Receivable);
            dt_row["as_fee"] = sArg_AS_Fee;

            dt_row["2020_m1"] = sArg_2020_M1;
            dt_row["2020_m2"] = sArg_2020_M2;
            dt_row["2020_m3"] = sArg_2020_M3;
            dt_row["2020_m4"] = sArg_2020_M4;
            dt_row["2020_m5"] = sArg_2020_M5;
            dt_row["2020_m6"] = sArg_2020_M6;
            dt_row["2020_m7"] = sArg_2020_M7;
            dt_row["2020_m8"] = sArg_2020_M8;
            dt_row["2020_m9"] = sArg_2020_M9;
            dt_row["2020_m10"] = sArg_2020_M10;
            dt_row["2020_m11"] = sArg_2020_M11;
            dt_row["2020_m12"] = sArg_2020_M12;

            dt_row["2021_m1"] = sArg_2021_M1;
            dt_row["2021_m2"] = sArg_2021_M2;
            dt_row["2021_m3"] = sArg_2021_M3;
            dt_row["2021_m4"] = sArg_2021_M4;
            dt_row["2021_m5"] = sArg_2021_M5;
            dt_row["2021_m6"] = sArg_2021_M6;
            dt_row["2021_m7"] = sArg_2021_M7;
            dt_row["2021_m8"] = sArg_2021_M8;
            dt_row["2021_m9"] = sArg_2021_M9;
            dt_row["2021_m10"] = sArg_2021_M10;
            dt_row["2021_m11"] = sArg_2021_M11;
            dt_row["2021_m12"] = sArg_2021_M12;


            dt_row["logis_ok"] = sArg_Logis_OK;
            dt_row["sales_man_name"] = sArg_Sales_Man_Name;

            _tbl.Rows.Add(dt_row);
        }

        private void display_Grid_Add_Blank()
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            _tbl.Rows.Add(dt_row);
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sCHK;

            sCHK = grd_List_View.GetRowCellDisplayText(e.RowHandle, e.Column.FieldName).Trim();

            if (sCHK == "입금")
            {
                e.Appearance.BackColor = Color.FromArgb(0, 0, 192);
                e.Appearance.ForeColor = Color.White;
            }

            if (sCHK == "예정")
            {
                e.Appearance.BackColor = Color.FromArgb(224, 224, 224);
                e.Appearance.ForeColor = Color.Gray;
            }

            if (sCHK == "성공")
            {
                e.Appearance.BackColor = Color.FromArgb(255, 192, 255);
                e.Appearance.ForeColor = Color.FromArgb(32, 32, 32);
            }
        }

        private void frmLiquidation_Status_1_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Sales_Man_Name.Text = "ALL";

            //=====
            cmd_Search_Click(null, null);
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iColumn, iRowHandle;
            string sField_Name, sCust_Name;

            //=====
            sField_Name = grd_List_View.FocusedColumn.FieldName;

            iRowHandle = grd_List_View.FocusedRowHandle;

            iColumn = grd_List_View.FocusedColumn.ColumnHandle;

            if (sField_Name == "curr" || sField_Name == "payment" || sField_Name == "deposit" || sField_Name == "receivable")
            {
                if (iRowHandle >= 0)
                {
                    //=====
                    sCust_Name = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();

                    //=====
                    SqlDataReader dr_1;

                    dr_1 = dr_1 = f_lq_dev_status.get_Liquidation_Status_Customer_Name(sCust_Name);
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();

                        txt_Cust_Name.Text = sCust_Name;
                        txt_Money_Curr.Text = dr_1["CURR"].ToString().Trim();
                        txt_Money_Payment.Text = Common.convert_Number_Format(dr_1["PAYMENT"].ToString().Trim());
                        txt_Money_Deposit.Text = Common.convert_Number_Format(dr_1["DEPOSIT"].ToString().Trim());
                        txt_Money_Receivable.Text = Common.convert_Number_Format(dr_1["RECEIVABLE"].ToString().Trim());
                        mom_Money_Status.Text = dr_1["MONEY_STATUS"].ToString().Trim();

                        pnl_Money_Status.Location = new Point(480, 182);
                        pnl_Money_Status.Visible = true;
                    }
                    dr_1.Close();
                }
            }
            else
            {
                if (iRowHandle >= 0)
                {
                    cmd_Detail_Search_Click(null, null);
                }
            }
        }

        private void txt_Money_Payment_Leave(object sender, EventArgs e)
        {
            //=====
            string sPayment, sDeposit;

            sPayment = txt_Money_Payment.Text;
            sDeposit = txt_Money_Deposit.Text;

            if (sPayment == "") sPayment = "0";
            if (sDeposit == "") sDeposit = "0";

            txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();
        }

        private void txt_Money_Deposit_Leave(object sender, EventArgs e)
        {
            //=====
            string sPayment, sDeposit;

            sPayment = txt_Money_Payment.Text;
            sDeposit = txt_Money_Deposit.Text;

            if (sPayment == "") sPayment = "0";
            if (sDeposit == "") sDeposit = "0";

            txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();
        }

        private void cmd_Money_Status_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCust_Name, sCurr, sPayment, sDeposit, sRecivable, sMoney_Status;

            //=====
            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀")
            {
                //=====
                DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?\0\0\0\0\0 \n\r", "[ 저장 ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }

                sCust_Name = txt_Cust_Name.Text;
                sCurr = txt_Money_Curr.Text;
                sPayment = txt_Money_Payment.Text.Replace(",", "");
                sDeposit = txt_Money_Deposit.Text.Replace(",", "");

                if (sPayment == "") sPayment = "0";
                if (sDeposit == "") sDeposit = "0";

                txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();

                sRecivable = txt_Money_Receivable.Text.Replace(",", "");

                sMoney_Status = mom_Money_Status.Text.Replace(",", "");

                //=====
                sResult = f_lq_dev_status.update_Liquidation_Status(sCust_Name, sCurr, sPayment, sDeposit, sRecivable, sMoney_Status);

                //=====
                pnl_Money_Status.Visible = false;

                cmd_Search_Click(null, null);
            }
            else
            {
                XtraMessageBox.Show("관리팀 권한 입니다...!\0\0\0\0\0 \n\r", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
        }

        private void cmd_Money_Status_Close_Click(object sender, EventArgs e)
        {
            //=====
            pnl_Money_Status.Visible = false;
        }

        private void pnl_Money_Status_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Money_Status_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Money_Status.Left += e.X - PanelMouseDownLocation.X;
                pnl_Money_Status.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            //=====
            txt_Cust_Name_1.Text = "";

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            //=====
            if (iRowHandle >= 0)
            {
                txt_Cust_Name_1.Text = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();
                Application.DoEvents();

                cmd_Detail_Search_Click(null, null);
            }
        }

        private void cmd_Detail_Search_Click(object sender, EventArgs e)
        {
            //=====
            txt_Contract_Date.Text = ""; txt_Sales_Name.Text = ""; txt_Contract_Amount.Text = ""; txt_Contract_Deposit.Text = ""; txt_Contract_Misu.Text = ""; mom_Deposit_Status.Text = "";
            txt_AS_Amount.Text = ""; mem_AS_Status.Text = ""; mem_Remark.Text = "";
            txt_PIC_Name.Text = ""; txt_PIC_Email.Text = ""; txt_PIC_Tel.Text = "";
            
            //=====
            if (txt_Cust_Name_1.Text.Trim() == "") return;
            
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            SqlDataReader dr_1;
            
            //=====
            dr_1 = dr_1 = f_lq_dev_status.get_Liquidation_Status_Customer_Name(txt_Cust_Name_1.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();

                if (dr_1["CONTRACT_DATE"].ToString().Trim() != "")
                    txt_Contract_Date.Text = dr_1["CONTRACT_DATE"].ToString().Trim().Substring(0, 4) + "-" + dr_1["CONTRACT_DATE"].ToString().Trim().Substring(4, 2);

                txt_Sales_Name.Text = dr_1["SALES_MAN"].ToString().Trim();
                txt_Contract_Amount.Text = Common.convert_Number_Format(dr_1["PAYMENT"].ToString().Trim());
                txt_Contract_Deposit.Text = Common.convert_Number_Format(dr_1["DEPOSIT"].ToString().Trim());
                txt_Contract_Misu.Text = Common.convert_Number_Format(dr_1["RECEIVABLE"].ToString().Trim());
                mom_Deposit_Status.Text = dr_1["MONEY_STATUS"].ToString().Trim();

                txt_AS_Amount.Text = dr_1["MAINTENANCE_PRICE"].ToString().Trim();
                mem_AS_Status.Text = dr_1["MAINTENANCE_MEMO"].ToString().Trim();
                mem_Remark.Text = dr_1["REMARK"].ToString().Trim();

                txt_PIC_Name.Text = dr_1["PIC_NAME"].ToString().Trim();
                txt_PIC_Email.Text = dr_1["PIC_EMAIL"].ToString().Trim();
                txt_PIC_Tel.Text = dr_1["PIC_TEL"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cbo_Sales_Man_Name_SelectedIndexChanged(object sender, EventArgs e)
        {
            //=====
            cmd_Search_Click(null, null);
        }







    }
}