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
    public partial class frmLiquidation_Status : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        DataTable _tbl_status = new DataTable();

        //=====
        Point PanelMouseDownLocation;

        //=====
        int iFG_Row_Count;

        public frmLiquidation_Status()
        {
            InitializeComponent();

            //===== 초기화
            CreateTable();
            CreateTable_2();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("db", typeof(string));
            _tbl.Columns.Add("i_erp", typeof(string));
            _tbl.Columns.Add("i_cus", typeof(string));
            _tbl.Columns.Add("i_bom", typeof(string));
            _tbl.Columns.Add("i_wh", typeof(string));
            _tbl.Columns.Add("p_ins", typeof(string));
            _tbl.Columns.Add("p_lgc", typeof(string));
            _tbl.Columns.Add("p_com", typeof(string));
            _tbl.Columns.Add("remark", typeof(string));
            _tbl.Columns.Add("money_status", typeof(string));

            _tbl.Columns.Add("contract_date", typeof(string));
            _tbl.Columns.Add("curr", typeof(string));
            _tbl.Columns.Add("payment", typeof(string));
            _tbl.Columns.Add("deposit", typeof(string));
            _tbl.Columns.Add("receivable", typeof(string));

            _tbl.Columns.Add("maintenance_price", typeof(string));
            _tbl.Columns.Add("maintenance_memo", typeof(string));

            _tbl.Columns.Add("y2019", typeof(string));
            _tbl.Columns.Add("y2020", typeof(string));
            _tbl.Columns.Add("y2021", typeof(string));

            _tbl.Columns.Add("pic_name", typeof(string));
            _tbl.Columns.Add("pic_email", typeof(string));
            _tbl.Columns.Add("pic_tel", typeof(string));

            _tbl.Columns.Add("sales_man_name", typeof(string));  

            return _tbl;
        }

        private DataTable CreateTable_2()
        {
            //=====
            _tbl_status.Columns.Add("seq", typeof(string));
            _tbl_status.Columns.Add("cust_name", typeof(string));
            _tbl_status.Columns.Add("liq_no", typeof(string));
            _tbl_status.Columns.Add("bom", typeof(string));
            _tbl_status.Columns.Add("erp_imp", typeof(string));
            _tbl_status.Columns.Add("erp_exp", typeof(string));
            _tbl_status.Columns.Add("customs_imp", typeof(string));
            _tbl_status.Columns.Add("customs_exp", typeof(string));
            _tbl_status.Columns.Add("wh", typeof(string));            

            return _tbl_status;
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSeq, sCust_Name, sDB, sI_Erp, sI_Cus, sI_Bom, sI_Wh, sP_Ins, sP_Lgc, sP_Com, sMoney_Status, sRemark, sSales_Man_Name;
            string sMaintenance_Price, sMaintenance_Memo, sPic_Name, sPic_Email, sPic_Tel, sY2019, sY2020, sY2021, sMaintenance_Month, sMaintenance_Start;
            string sContract_Date, sCurr, sPayment, sDeposit, sReceivable;

            //=====
            SqlDataReader dr_1, dr_2;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();
            iFG_Row_Count = 0;

            dr_1 = f_lq_dev_status.get_Liquidation_Status();              
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    
                    //=====
                    sSeq = dr_1["seq"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();
                    sDB = dr_1["db"].ToString().Trim();
                    sI_Erp = dr_1["i_erp"].ToString().Trim();
                    sI_Cus = dr_1["i_cus"].ToString().Trim();
                    sI_Bom = dr_1["i_bom"].ToString().Trim();
                    sI_Wh = dr_1["i_wh"].ToString().Trim();
                    sP_Ins = dr_1["p_ins"].ToString().Trim();
                    sP_Lgc = dr_1["p_lgc"].ToString().Trim();
                    sP_Com = dr_1["p_com"].ToString().Trim();
                    sMoney_Status = dr_1["money_status"].ToString().Trim();
                    sRemark = dr_1["remark"].ToString().Trim();

                    sContract_Date = dr_1["CONTRACT_DATE"].ToString().Trim();
                    if (sContract_Date.Length == 6)
                        sContract_Date = sContract_Date.Substring(0, 4) + "-" + sContract_Date.Substring(4, 2);
                    sCurr = dr_1["CURR"].ToString().Trim();
                    sPayment = dr_1["PAYMENT"].ToString().Trim();
                    sDeposit = dr_1["DEPOSIT"].ToString().Trim();
                    sReceivable = dr_1["RECEIVABLE"].ToString().Trim();

                    sMaintenance_Price = dr_1["maintenance_price"].ToString().Trim();
                    sMaintenance_Memo = dr_1["maintenance_memo"].ToString().Trim();
                    sMaintenance_Start = dr_1["maintenance_start"].ToString().Trim();
                    sPic_Name = dr_1["pic_name"].ToString().Trim();
                    sPic_Email = dr_1["pic_email"].ToString().Trim();
                    sPic_Tel = dr_1["pic_tel"].ToString().Trim();
                    sSales_Man_Name = dr_1["sales_man"].ToString().Trim();

                    sY2019 = "";
                    //===== A/S 시작일이 없다면 비용정보를 가져올 필요가 없다.
                    if (sMaintenance_Start != "")
                    {
                        //===== A/S 시작일이 2019년보다 작거나 같다면 2019년 A/S 비용 정보를 가져온다.
                        if (int.Parse(sMaintenance_Start.Substring(0, 4)) <= 2019)
                        {
                            for (int i = 1; i < 13; i++)
                            {
                                if (i < 10)
                                    sMaintenance_Month = "2019" + "0" + i.ToString();
                                else
                                    sMaintenance_Month = "2019" + i.ToString();

                                if (int.Parse(sMaintenance_Start) > int.Parse(sMaintenance_Month))
                                {
                                    //===== A/S 시작 전을 표시하는 아이콘 반영
                                    sY2019 = sY2019 + sMaintenance_Month.Substring(4, 2) + ":▨ ";
                                }
                                else
                                {
                                    //===== A/S 시작 후
                                    dr_2 = f_lq_maintenance_price.get_Maintenance_Price(sCust_Name, sMaintenance_Month);
                                    if (dr_2.HasRows)
                                    {
                                        dr_2.Read();
                                        if(dr_2["status"].ToString().Trim()=="Y")
                                            sY2019 = sY2019 + sMaintenance_Month.Substring(4, 2) + ":■ ";
                                        else
                                            sY2019 = sY2019 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    else
                                    {
                                        sY2019 = sY2019 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    dr_2.Close();
                                }

                                if(i==3 || i==6 || i==9)
                                    sY2019 = sY2019 + "\n";
                                   
                            }
                        }
                    }

                    sY2020 = "";
                    //===== A/S 시작일이 없다면 비용정보를 가져올 필요가 없다.
                    if (sMaintenance_Start != "")
                    {
                        //===== A/S 시작일이 2020년보다 작거나 같다면 2020년 A/S 비용 정보를 가져온다.
                        if (int.Parse(sMaintenance_Start.Substring(0, 4)) <= 2020)
                        {
                            for (int i = 1; i < 13; i++)
                            {
                                if (i < 10)
                                    sMaintenance_Month = "2020" + "0" + i.ToString();
                                else
                                    sMaintenance_Month = "2020" + i.ToString();

                                if (int.Parse(sMaintenance_Start) > int.Parse(sMaintenance_Month))
                                {
                                    //===== A/S 시작 전을 표시하는 아이콘 반영
                                    sY2020 = sY2020 + sMaintenance_Month.Substring(4, 2) + ":▨ ";
                                }
                                else
                                {
                                    //===== A/S 시작 후
                                    dr_2 = f_lq_maintenance_price.get_Maintenance_Price(sCust_Name, sMaintenance_Month);
                                    if (dr_2.HasRows)
                                    {
                                        dr_2.Read();
                                        if (dr_2["status"].ToString().Trim() == "Y")
                                            sY2020 = sY2020 + sMaintenance_Month.Substring(4, 2) + ":■ ";
                                        else
                                            sY2020 = sY2020 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    else
                                    {
                                        sY2020 = sY2020 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    dr_2.Close();
                                }

                                if (i == 3 || i == 6 || i == 9)
                                    sY2020 = sY2020 + "\n";

                            }
                        }
                    }

                    sY2021 = "";
                    //===== A/S 시작일이 없다면 비용정보를 가져올 필요가 없다.
                    if (sMaintenance_Start != "")
                    {
                        //===== A/S 시작일이 2021년보다 작거나 같다면 2021년 A/S 비용 정보를 가져온다.
                        if (int.Parse(sMaintenance_Start.Substring(0, 4)) <= 2021)
                        {
                            for (int i = 1; i < 13; i++)
                            {
                                if (i < 10)
                                    sMaintenance_Month = "2021" + "0" + i.ToString();
                                else
                                    sMaintenance_Month = "2021" + i.ToString();

                                if (int.Parse(sMaintenance_Start) > int.Parse(sMaintenance_Month))
                                {
                                    //===== A/S 시작 전을 표시하는 아이콘 반영
                                    sY2021 = sY2021 + sMaintenance_Month.Substring(4, 2) + ":▨ ";
                                }
                                else
                                {
                                    //===== A/S 시작 후
                                    dr_2 = f_lq_maintenance_price.get_Maintenance_Price(sCust_Name, sMaintenance_Month);
                                    if (dr_2.HasRows)
                                    {
                                        dr_2.Read();
                                        if (dr_2["status"].ToString().Trim() == "Y")
                                            sY2021 = sY2021 + sMaintenance_Month.Substring(4, 2) + ":■ ";
                                        else
                                            sY2021 = sY2021 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    else
                                    {
                                        sY2021 = sY2021 + sMaintenance_Month.Substring(4, 2) + ":□ ";
                                    }
                                    dr_2.Close();
                                }

                                if (i == 3 || i == 6 || i == 9)
                                    sY2021 = sY2021 + "\n";

                            }
                        }
                    }
                    

                    //==
                    display_Grid_DataSet(sSeq, sCust_Name, sDB, sI_Erp, sI_Cus, sI_Bom, sI_Wh, sP_Ins, sP_Lgc, sP_Com, sMoney_Status, sRemark, sContract_Date, sCurr, sPayment, sDeposit, sReceivable,
                                         sMaintenance_Price, sMaintenance_Memo, sPic_Name, sPic_Email, sPic_Tel, sY2019, sY2020, sY2021, sSales_Man_Name);
                    Application.DoEvents();
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
           
            Cursor.Current = Cursors.Default; Application.DoEvents();
            //SplashScreenManager.CloseForm(false);
        }

        private void display_Grid_DataSet(string sArg_Seq, string sArg_Cust_Name, string sArg_DB, string sArg_I_Erp, string sArg_I_Cus, string sArg_I_Bom, string sArg_I_Wh, string sArg_P_Ins,
                                          string sArg_P_Lgc, string sArg_P_Com, string sArg_Money_Status, string sArg_Remark, string sArg_Contract_Date, string sArg_Curr, string sArg_Payment, string sArg_Deposit, string sArg_Receivable,
                                          string sArg_Maintenance_Price, string sArg_Maintenance_Memo, string sArg_Pic_Name, string sArg_Pic_Email, string sArg_Pic_Tel, string sArg_Y2019, string sArg_Y2020, string sArg_Y2021,
                                          string sArg_Sales_Man_Name)
        {
            //=====
            DataRow dt_row = null;

            if (cbo_Sales_Man_Name.Text == sArg_Sales_Man_Name)
            {
                //=====
                dt_row = _tbl.NewRow();

                iFG_Row_Count = iFG_Row_Count + 1;
                dt_row["seq"] = iFG_Row_Count.ToString();
                
                dt_row["cust_name"] = sArg_Cust_Name;
                dt_row["db"] = sArg_DB;
                dt_row["i_erp"] = sArg_I_Erp;
                dt_row["i_cus"] = sArg_I_Cus;
                dt_row["i_bom"] = sArg_I_Bom;
                dt_row["i_wh"] = sArg_I_Wh;
                dt_row["p_ins"] = sArg_P_Ins;
                dt_row["p_lgc"] = sArg_P_Lgc;
                dt_row["p_com"] = sArg_P_Com;
                dt_row["money_status"] = sArg_Money_Status;
                dt_row["remark"] = sArg_Remark;

                dt_row["contract_date"] = sArg_Contract_Date;
                dt_row["curr"] = sArg_Curr;
                dt_row["payment"] = Common.convert_Number_Format(sArg_Payment);
                dt_row["deposit"] = Common.convert_Number_Format(sArg_Deposit);
                dt_row["receivable"] = Common.convert_Number_Format(sArg_Receivable);

                dt_row["maintenance_price"] = sArg_Maintenance_Price;
                dt_row["maintenance_memo"] = sArg_Maintenance_Memo;

                dt_row["y2019"] = sArg_Y2019;
                dt_row["y2020"] = sArg_Y2020;
                dt_row["y2021"] = sArg_Y2021;

                dt_row["pic_name"] = sArg_Pic_Name;
                dt_row["pic_email"] = sArg_Pic_Email;
                dt_row["pic_tel"] = sArg_Pic_Tel;
                dt_row["sales_man_name"] = sArg_Sales_Man_Name;

                _tbl.Rows.Add(dt_row);
            }
            else
            {
                if (cbo_Sales_Man_Name.Text == "ALL")
                {
                    //=====
                    dt_row = _tbl.NewRow();

                    iFG_Row_Count = iFG_Row_Count + 1;
                    dt_row["seq"] = iFG_Row_Count.ToString();

                    dt_row["cust_name"] = sArg_Cust_Name;
                    dt_row["db"] = sArg_DB;
                    dt_row["i_erp"] = sArg_I_Erp;
                    dt_row["i_cus"] = sArg_I_Cus;
                    dt_row["i_bom"] = sArg_I_Bom;
                    dt_row["i_wh"] = sArg_I_Wh;
                    dt_row["p_ins"] = sArg_P_Ins;
                    dt_row["p_lgc"] = sArg_P_Lgc;
                    dt_row["p_com"] = sArg_P_Com;
                    dt_row["money_status"] = sArg_Money_Status;
                    dt_row["remark"] = sArg_Remark;

                    dt_row["contract_date"] = sArg_Contract_Date;
                    dt_row["curr"] = sArg_Curr;
                    dt_row["payment"] = Common.convert_Number_Format(sArg_Payment);
                    dt_row["deposit"] = Common.convert_Number_Format(sArg_Deposit);
                    dt_row["receivable"] = Common.convert_Number_Format(sArg_Receivable);

                    dt_row["maintenance_price"] = sArg_Maintenance_Price;
                    dt_row["maintenance_memo"] = sArg_Maintenance_Memo;

                    dt_row["y2019"] = sArg_Y2019;
                    dt_row["y2020"] = sArg_Y2020;
                    dt_row["y2021"] = sArg_Y2021;

                    dt_row["pic_name"] = sArg_Pic_Name;
                    dt_row["pic_email"] = sArg_Pic_Email;
                    dt_row["pic_tel"] = sArg_Pic_Tel;
                    dt_row["sales_man_name"] = sArg_Sales_Man_Name;

                    _tbl.Rows.Add(dt_row);
                }
            }
        }

        private void frmLiquidation_Status_Load(object sender, EventArgs e)
        {
            //=====
            cbo_Sales_Man_Name.Text = "ALL";

            //=====
            cmd_Search_Click(null, null);

        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            string sCHK;

            sCHK = grd_List_View.GetRowCellDisplayText(e.RowHandle, e.Column.FieldName).Trim();
                       
            if (sCHK == "OK")
            {
                e.Appearance.BackColor = Color.Green;
                e.Appearance.ForeColor = Color.White;
            }

            if (sCHK == "개발중")
            {
                e.Appearance.ForeColor = Color.Red;
            }

            if (sCHK == "진행중")
            {
                e.Appearance.ForeColor = Color.Blue;
            }
        }        

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_InputDate_View_Click(object sender, EventArgs e)
        {
            //=====
            string sSeq, sCust_Name;
            string sLiq_No, sqlText, sConn_FLMS_Check = "", slab_BOM_DT_1 = "", slab_BOM_DT_2 = "";
            string slab_ERP_Inv_Import_DT_1 = "", slab_ERP_Inv_Import_DT_2 = "";
            string slab_ERP_Inv_Export_DT_1 = "", slab_ERP_Inv_Export_DT_2 = "";
            string lab_eCustoms_Import_DT_1 = "", lab_eCustoms_Import_DT_2 = "";
            string lab_eCustoms_Export_DT_1 = "", lab_eCustoms_Export_DT_2 = "";
            string sWH_Month = "";

            //=====
            SqlDataReader dr_1, dr_2, dr_3;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_status.Clear(); Application.DoEvents();
            grd_List_DateStatus.DataSource = null; Application.DoEvents();                     

            dr_1 = f_lq_dev_status.get_Liquidation_Status();
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = dr_1["seq"].ToString().Trim();
                    sCust_Name = dr_1["cust_name"].ToString().Trim();

                    //=====
                    SqlCommand sqlcmd, sqlcmd2;
                    SqlConnection Conn_FLMS;

                    Conn_FLMS = new SqlConnection(); //DB클래스의 Static멤버를 설정. 이후에 어디에서든 접근 가능.
                    sConn_FLMS_Check = "Y";
                    //===== New Network
                    switch (sCust_Name)
                    {
                        case "1. 이노렉스":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_INNO_T;pwd=FLMS_INNO_T;database=FLMS_INNO_T;MultipleActiveResultSets=True;";
                            break;
                        case "2. KH-ELTEC":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_KH_ELTEC;pwd=KH_ELTEC;database=FLMS_KH_ELTEC;MultipleActiveResultSets=True;";
                            break;
                        case "3. ESD-WORK":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_ESD;pwd=ESD;database=FLMS_ESD;MultipleActiveResultSets=True;";
                            break;
                        case "4. 옵트론텍":
                            Conn_FLMS.ConnectionString = "server=116.97.118.126;uid=fm;pwd=fm1234;database=FMCL_OPTVINA;MultipleActiveResultSets=True;";
                            break;
                        case "5. 에니원":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_ANYONE;pwd=FLMS_ANYONE;database=FLMS_ANYONE;MultipleActiveResultSets=True;";
                            break;
                        case "6. K&PE":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_KNPE;pwd=FLMS_KNPE;database=FLMS_KNPE;MultipleActiveResultSets=True;";
                            break;
                        case "7. 알머스":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_AM;pwd=FLMS_AM;database=FLMS_ALMUS;MultipleActiveResultSets=True;";
                            break;
                        case "8. CU-TECH":
                            Conn_FLMS.ConnectionString = "server=203.242.219.183;uid=FLMS_CU_TECH;pwd=FLMS_CU_TECH;database=FLMS_CU_TECH;MultipleActiveResultSets=True;";
                            break;
                        default:
                            sConn_FLMS_Check = "N";
                            break;
                    }

                    //===== DB 접속 정보가 있는 경우만 자료를 가져올 수 있음
                    if (sConn_FLMS_Check != "N")
                    {
                        Conn_FLMS.Open();

                        sqlText = "SELECT * FROM F_LQ_LIQ_NO ORDER BY SEQ ";
                        sqlcmd = new SqlCommand();
                        sqlcmd.CommandText = sqlText;
                        sqlcmd.Connection = Conn_FLMS;

                        try
                        {
                            dr_2 = sqlcmd.ExecuteReader();
                            if (dr_2.HasRows)
                            {
                                while (dr_2.Read())
                                {
                                    sLiq_No = dr_2["LIQ_NO"].ToString().Trim();


                                    //====== BOM Date 가져오기
                                    sqlText = "SELECT REG_DATE FROM F_LQ_BOM_MAIN_2 WHERE REG_DATE = (SELECT MIN(REG_DATE) FROM F_LQ_BOM_MAIN_2 WHERE LIQ_NO ='" + sLiq_No + "') " +
                                                             " OR REG_DATE = (SELECT MAX(REG_DATE) FROM F_LQ_BOM_MAIN_2 WHERE LIQ_NO ='" + sLiq_No + "') " +
                                          " GROUP BY REG_DATE ORDER BY REG_DATE ASC ";

                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;

                                    slab_BOM_DT_1 = ""; 
                                    slab_BOM_DT_2 = "";

                                    dr_3 = sqlcmd2.ExecuteReader();                                 
                                    if (dr_3.HasRows)
                                    {
                                        while (dr_3.Read())
                                        {
                                            if (slab_BOM_DT_1 == "" && slab_BOM_DT_2 == "")
                                                slab_BOM_DT_1 = Common.convert_8_DateTime(dr_3["REG_DATE"].ToString().Trim());
                                            else
                                                if (slab_BOM_DT_1 != "" && slab_BOM_DT_2 == "") slab_BOM_DT_2 = Common.convert_8_DateTime(dr_3["REG_DATE"].ToString().Trim());
                                        }

                                        if (slab_BOM_DT_1 != "" && slab_BOM_DT_2 == "") slab_BOM_DT_2 = slab_BOM_DT_1;
                                    }
                                    dr_3.Close();                                   

                                    //===== ERP Import Date 가져오기    
                                    sqlText = "SELECT CUSTOMS_DATE FROM F_LQ_IMPORT_INV WHERE CUSTOMS_DATE = (SELECT MIN(CUSTOMS_DATE) FROM F_LQ_IMPORT_INV WHERE LIQ_NO ='" + sLiq_No + "' AND CUSTOMS_DATE <> '') " +
                                                                          " OR CUSTOMS_DATE = (SELECT MAX(CUSTOMS_DATE) FROM F_LQ_IMPORT_INV WHERE LIQ_NO ='" + sLiq_No + "' AND CUSTOMS_DATE <> '') " +
                                                       " GROUP BY CUSTOMS_DATE ORDER BY CUSTOMS_DATE ASC ";

                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;
                                    
                                    slab_ERP_Inv_Import_DT_1 = "";
                                    slab_ERP_Inv_Import_DT_2 = "";

                                    dr_3 = sqlcmd2.ExecuteReader();
                                    if (dr_3.HasRows)
                                    {
                                        while (dr_3.Read())
                                        {
                                            if (slab_ERP_Inv_Import_DT_1 == "" && slab_ERP_Inv_Import_DT_2 == "")
                                                slab_ERP_Inv_Import_DT_1 = Common.convert_8_DateTime(dr_3["CUSTOMS_DATE"].ToString().Trim());
                                            else
                                                if (slab_ERP_Inv_Import_DT_1 != "" && slab_ERP_Inv_Import_DT_2 == "") slab_ERP_Inv_Import_DT_2 = Common.convert_8_DateTime(dr_3["CUSTOMS_DATE"].ToString().Trim());
                                        }

                                        if (slab_ERP_Inv_Import_DT_1 != "" && slab_ERP_Inv_Import_DT_2 == "") slab_ERP_Inv_Import_DT_2 = slab_ERP_Inv_Import_DT_1;
                                    }
                                    dr_3.Close();

                                    //===== ERP Export Date 가져오기                                      
                                    sqlText = "SELECT CUSTOMS_DATE FROM F_LQ_EXPORT_INV WHERE CUSTOMS_DATE = (SELECT MIN(CUSTOMS_DATE) FROM F_LQ_EXPORT_INV WHERE LIQ_NO ='" + sLiq_No + "' AND CUSTOMS_DATE <> '') " +
                                                                 " OR CUSTOMS_DATE = (SELECT MAX(CUSTOMS_DATE) FROM F_LQ_EXPORT_INV WHERE LIQ_NO ='" + sLiq_No + "' AND CUSTOMS_DATE <> '') " +
                                              " GROUP BY CUSTOMS_DATE ORDER BY CUSTOMS_DATE ASC ";

                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;

                                    slab_ERP_Inv_Export_DT_1 = "";
                                    slab_ERP_Inv_Export_DT_2 = "";

                                    dr_3 = sqlcmd2.ExecuteReader();
                                    if (dr_3.HasRows)
                                    {
                                        while (dr_3.Read())
                                        {
                                            if (slab_ERP_Inv_Export_DT_1 == "" && slab_ERP_Inv_Export_DT_2 == "")
                                                slab_ERP_Inv_Export_DT_1 = Common.convert_8_DateTime(dr_3["CUSTOMS_DATE"].ToString().Trim());
                                            else
                                                if (slab_ERP_Inv_Export_DT_1 != "" && slab_ERP_Inv_Export_DT_2 == "") slab_ERP_Inv_Export_DT_2 = Common.convert_8_DateTime(dr_3["CUSTOMS_DATE"].ToString().Trim());
                                        }

                                        if (slab_ERP_Inv_Export_DT_1 != "" && slab_ERP_Inv_Export_DT_2 == "") slab_ERP_Inv_Export_DT_2 = slab_ERP_Inv_Export_DT_1;
                                    }
                                    dr_3.Close();

                                    //===== Customs Import Date 가져오기                                   
                                    sqlText = "SELECT ISS_DATE FROM F_LQ_ECOM_IN WHERE ISS_DATE = (SELECT MIN(ISS_DATE) FROM F_LQ_ECOM_IN WHERE LIQ_NO ='" + sLiq_No + "') " +
                                                          " OR ISS_DATE = (SELECT MAX(ISS_DATE) FROM F_LQ_ECOM_IN WHERE LIQ_NO ='" + sLiq_No + "') " +
                                          " GROUP BY ISS_DATE ORDER BY ISS_DATE ASC ";
                                    
                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;

                                    lab_eCustoms_Import_DT_1 = "";
                                    lab_eCustoms_Import_DT_2 = "";

                                    dr_3 = sqlcmd2.ExecuteReader();
                                    if (dr_3.HasRows)
                                    {
                                        while (dr_3.Read())
                                        {
                                            if (lab_eCustoms_Import_DT_1 == "" && lab_eCustoms_Import_DT_2 == "")
                                                lab_eCustoms_Import_DT_1 = Common.convert_8_DateTime(dr_3["ISS_DATE"].ToString().Trim());
                                            else
                                                if (lab_eCustoms_Import_DT_1 != "" && lab_eCustoms_Import_DT_2 == "") lab_eCustoms_Import_DT_2 = Common.convert_8_DateTime(dr_3["ISS_DATE"].ToString().Trim());
                                        }

                                        if (lab_eCustoms_Import_DT_1 != "" && lab_eCustoms_Import_DT_2 == "") lab_eCustoms_Import_DT_2 = lab_eCustoms_Import_DT_1;
                                    }
                                    dr_3.Close();

                                    //===== Customs Export Date 가져오기                                                                       
                                    sqlText = "SELECT ISS_DATE FROM F_LQ_ECOM_OUT WHERE ISS_DATE = (SELECT MIN(ISS_DATE) FROM F_LQ_ECOM_OUT WHERE LIQ_NO ='" + sLiq_No + "') " +
                                                           " OR ISS_DATE = (SELECT MAX(ISS_DATE) FROM F_LQ_ECOM_OUT WHERE LIQ_NO ='" + sLiq_No + "') " +
                                          " GROUP BY ISS_DATE ORDER BY ISS_DATE ASC ";

                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;

                                    lab_eCustoms_Export_DT_1 = "";
                                    lab_eCustoms_Export_DT_2 = "";

                                    dr_3 = sqlcmd2.ExecuteReader();
                                    if (dr_3.HasRows)
                                    {
                                        while (dr_3.Read())
                                        {
                                            if (lab_eCustoms_Export_DT_1 == "" && lab_eCustoms_Export_DT_2 == "")
                                                lab_eCustoms_Export_DT_1 = Common.convert_8_DateTime(dr_3["ISS_DATE"].ToString().Trim());
                                            else
                                                if (lab_eCustoms_Export_DT_1 != "" && lab_eCustoms_Export_DT_2 == "") lab_eCustoms_Export_DT_2 = Common.convert_8_DateTime(dr_3["ISS_DATE"].ToString().Trim());
                                        }

                                        if (lab_eCustoms_Export_DT_1 != "" && lab_eCustoms_Export_DT_2 == "") lab_eCustoms_Export_DT_2 = lab_eCustoms_Export_DT_1;
                                    }
                                    dr_3.Close();

                                    //===== W/H Date 가져오기
                                    sqlText = "SELECT * FROM F_LQ_WH_EXCEL_UPLOAD_DATE WHERE LIQ_NO ='" + sLiq_No + "' ORDER BY WH_MONTH DESC ";

                                    sqlcmd2 = new SqlCommand();
                                    sqlcmd2.CommandText = sqlText;
                                    sqlcmd2.Connection = Conn_FLMS;

                                    sWH_Month = "";

                                    dr_3 = sqlcmd2.ExecuteReader();
                                    if (dr_3.HasRows)
                                    {
                                        dr_3.Read();
                                        sWH_Month = dr_3["WH_MONTH"].ToString().Trim().Substring(0, 4) + "-" + dr_3["WH_MONTH"].ToString().Trim().Substring(4, 2);                                            
                                    }                                    
                                    dr_3.Close();

                                    display_Grid_DataSet2(sSeq, sCust_Name, sLiq_No, slab_BOM_DT_2, slab_ERP_Inv_Import_DT_2, slab_ERP_Inv_Export_DT_2, lab_eCustoms_Import_DT_2, lab_eCustoms_Export_DT_2, sWH_Month);
                                }
                            }
                            dr_2.Close();
                        }
                        catch (Exception ex)
                        {
                            Console.Write(ex.GetType().Name + ":" + ex.Message);
                            XtraMessageBox.Show("전산팀에 꼭 문의 바랍니다....!   " + "\n\r" + ex.Message + "\n\r" + sqlText);
                        }

                        //=====
                        Conn_FLMS.Close();
                    }
                    
                }
            }
            dr_1.Close();

            grd_List_DateStatus.DataSource = _tbl_status;
            grd_List_DateStatus_View.RefreshData();
            grd_List_DateStatus.RefreshDataSource();

            pnl_Input_Date_Status.Location = new Point(280, 182);
            pnl_Input_Date_Status.Visible = true;
        }       

        private void display_Grid_DataSet2(string sArg_Seq, string sArg_Cust_Name, string sArg_Liq_No, string sArg_BOM, string sArg_Erp_Imp, string sArg_Erp_Exp, 
                                           string sArg_Customs_Imp, string sArg_Customs_Exp, string sArg_WH)
        {

            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_status.NewRow();

            dt_row["seq"] = sArg_Seq;
            dt_row["cust_name"] = sArg_Cust_Name;
            dt_row["liq_no"] = sArg_Liq_No;
            dt_row["bom"] = sArg_BOM;
            dt_row["erp_imp"] = sArg_Erp_Imp;
            dt_row["erp_exp"] = sArg_Erp_Exp;
            dt_row["customs_imp"] = sArg_Customs_Imp;
            dt_row["customs_exp"] = sArg_Customs_Exp;
            dt_row["wh"] = sArg_WH;
            
            _tbl_status.Rows.Add(dt_row);
        }

        private void cmd_Close_Quit_Click(object sender, EventArgs e)
        {
            pnl_Input_Date_Status.Visible = false;
        }

        private void pnl_Input_Date_Status_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Input_Date_Status_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Input_Date_Status.Left += e.X - PanelMouseDownLocation.X;
                pnl_Input_Date_Status.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            string sField_Name;
            int iColumn, iRowHandle;

            sField_Name = grd_List_View.FocusedColumn.FieldName;

            iRowHandle = grd_List_View.FocusedRowHandle;

            iColumn = grd_List_View.FocusedColumn.ColumnHandle;

            if (sField_Name == "curr" || sField_Name == "payment" || sField_Name == "deposit" || sField_Name == "receivable")
            {
                if (iRowHandle >= 0)
                {
                    txt_Cust_Name.Text = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();
                    txt_Money_Curr.Text = grd_List_View.GetRowCellValue(iRowHandle, "curr").ToString().Trim();
                    txt_Money_Payment.Text = grd_List_View.GetRowCellValue(iRowHandle, "payment").ToString().Trim();
                    txt_Money_Deposit.Text = grd_List_View.GetRowCellValue(iRowHandle, "deposit").ToString().Trim();
                    txt_Money_Receivable.Text = grd_List_View.GetRowCellValue(iRowHandle, "receivable").ToString().Trim();
                    mom_Money_Status.Text = grd_List_View.GetRowCellValue(iRowHandle, "money_status").ToString().Trim();

                    pnl_Money_Status.Location = new Point(480, 182);
                    pnl_Money_Status.Visible = true;

                }
            }

            

        }

        private void cmd_Money_Status_Close_Click(object sender, EventArgs e)
        {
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

        private void cmd_Money_Status_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sSeq, sCust_Name, sCurr, sPayment, sDeposit, sRecivable, sMoney_Status;           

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
                sPayment = txt_Money_Payment.Text;
                sDeposit = txt_Money_Deposit.Text;

                if (sPayment == "") sPayment = "0";
                if (sDeposit == "") sDeposit = "0";

                txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();

                sRecivable = txt_Money_Receivable.Text;

                sMoney_Status = mom_Money_Status.Text;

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

        private void txt_Money_Payment_Leave(object sender, EventArgs e)
        {
            string sPayment, sDeposit;

            sPayment = txt_Money_Payment.Text;
            sDeposit = txt_Money_Deposit.Text;

            if (sPayment == "") sPayment = "0";
            if (sDeposit == "") sDeposit = "0";

            txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();
        }

        private void txt_Money_Deposit_Leave(object sender, EventArgs e)
        {
            string sPayment, sDeposit;

            sPayment = txt_Money_Payment.Text;
            sDeposit = txt_Money_Deposit.Text;

            if (sPayment == "") sPayment = "0";
            if (sDeposit == "") sDeposit = "0";

            txt_Money_Receivable.Text = (double.Parse(sPayment) - double.Parse(sDeposit)).ToString();
        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }
    }
}