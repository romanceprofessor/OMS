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
using DevExpress.XtraGrid.Views.Grid;

namespace OMS.Form
{
    public partial class frmMisu_Oversea : DevExpress.XtraEditors.XtraForm
    {
        DataTable _tbl = new DataTable();
        int iSeq;
        public frmMisu_Oversea()
        {
            InitializeComponent();
            CreateTable();
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("ptn_id", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("ref_no", typeof(string));
            _tbl.Columns.Add("etd_eta", typeof(string));
            _tbl.Columns.Add("iss_date", typeof(string));
            _tbl.Columns.Add("bal_krw", typeof(double));
            _tbl.Columns.Add("misu_contents", typeof(string));
            _tbl.Columns.Add("slip_no", typeof(string));
            _tbl.Columns.Add("sales_id", typeof(string));
            _tbl.Columns.Add("sales_name", typeof(string));
            _tbl.Columns.Add("r_confirm", typeof(string));
            _tbl.Columns.Add("gubun_sa", typeof(string));
            _tbl.Columns.Add("gubun_io", typeof(string));
            _tbl.Columns.Add("status", typeof(string));   
            _tbl.Columns.Add("status_color", typeof(string));   

            return _tbl;
        }

        private void cmd_Misu_Cal_Click(object sender, EventArgs e)
        {
            iSeq = 1;

            //===== Air 집계
            AirFreight_Misu();

            //===== Ocean 집계
            OceanFreight_Misu();

            Application.DoEvents();

            //=====
            XtraMessageBox.Show("집계완료 !!!");

            cmd_Search_Click(null, null);

        }

        private void AirFreight_Misu()
        {
            //=====
            int iRow_Count = 0;
            string sDate_1, sDate_2, sResult;
            string sMBL_No, sHBL_No;
            string sGubun_MH, sDC_No, sDC_Seq, sPartner_ID, sPartner_Name, sIss_Date;
            string sDC_No_Full, sBal_Fore, sMisu_Contents;
            string[] sBalance_Split = null;
            string sBalance, sBalance_Type, sSlip_No, sETD_ETA;
            string sBalance_String, sGubun_IO, sF_W_ID, sW_W_ID, sF_W_Name;
            string sApply_Day, sMisu_Day_Temp, sDiff_Day, sStatusColor;
            DateTime dDayTemp;
            //=====
            SqlDataReader dr_1, dr_2, dr_3, dr_4;

            //=====
            sDate_1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate_2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate_1 == "" || sDate_2 == "")
            {
                XtraMessageBox.Show("집계 날짜를 선택해주세요 !!!");
                return;
            }

            //=====
            dr_1 = f_om_misu_oversea.get_AA_Partner(sDate_1, sDate_2);
            if (dr_1 == null) return;

            dr_1 = f_om_misu_oversea.get_AA_Partner(sDate_1, sDate_2);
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
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null;
            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            Application.DoEvents();

            //=====
            iRow_Count = 0;

            dr_1 = f_om_misu_oversea.get_AA_Partner(sDate_1, sDate_2);
            if (dr_1.HasRows)
            {
                //===== 항공 미수 Data 지우고
                sResult = f_om_misu_oversea.delete_MISU_Oversea("A");

                //=====
                while (dr_1.Read())
                {
                    
                    //=====                    
                    sMBL_No = dr_1["MBL_NO"].ToString().Trim();
                    sHBL_No = dr_1["HBL_NO"].ToString().Trim();
                    sGubun_MH = dr_1["GUBUN_MH"].ToString().Trim();
                    sDC_No = dr_1["DC_REF_NO"].ToString().Trim();
                    sDC_Seq = dr_1["D_SEQ"].ToString().Trim();
                    sPartner_ID = dr_1["PARTNER_ID"].ToString().Trim();
                    sPartner_Name = dr_1["PARTNER_NAME"].ToString().Trim();
                    sETD_ETA = dr_1["ETD_ETA"].ToString().Trim();
                    sIss_Date = dr_1["ISS_DATE"].ToString().Trim();
                    sGubun_IO = dr_1["GUBUN_IO"].ToString().Trim();
                    sF_W_ID = dr_1["f_wid"].ToString().Trim();
                    sW_W_ID = dr_1["w_id"].ToString().Trim();
                    sF_W_Name = "";
                    sSlip_No = "";

                    if (sF_W_ID == "")
                        sF_W_ID = sW_W_ID;

                    dr_2 = f_om_misu_oversea.get_CO_User(sF_W_ID);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        sF_W_Name = dr_2["USER_KNAME"].ToString().Trim();                       
                    }
                    dr_2.Close();

                    if (sGubun_MH == "M")                    
                        sMisu_Contents = sMBL_No;                                            
                    else                    
                        sMisu_Contents = sMBL_No + ", " + sHBL_No;                                           
                   
                    if (sDC_No == "")
                        sDC_No_Full = "";
                    else
                        sDC_No_Full = sDC_No + "-" + sDC_Seq;

                    dr_4 = f_om_misu_oversea.get_De_Wi_Body_No_Seq(sDC_No + sDC_Seq);
                    if (dr_4.HasRows)
                    {
                        dr_4.Read();
                        sBal_Fore = double.Parse(dr_4["bal_fore"].ToString()).ToString("#,##0.00");
                        if (sBal_Fore != "0.00")
                        {
                            //===== 전표 번호 가져오기
                            sBalance = "";
                            sBalance_Type = "";
                            sBalance_String = f_om_misu_oversea.get_AA_PTN_Sub_Summary(sDC_No, sDC_Seq);
                            if (sBalance_String != "")
                            {
                                sBalance_Split = sBalance_String.Split(new char[] { '/' });
                                sBalance_Type = sBalance_Split[0];
                                sBalance = sBalance_Split[1];                               

                                //===== 전표 Table 검색
                                if (sBalance_Type == "D")
                                    dr_3 = f_om_misu_oversea.get_Slip_Main(sDC_No + "-" + sDC_Seq, " 'AR' ");
                                else
                                    dr_3 = f_om_misu_oversea.get_Slip_Main(sDC_No + "-" + sDC_Seq, " 'AP' ");

                                if (dr_3.HasRows)
                                {
                                    dr_3.Read();
                                    sSlip_No = dr_3["SLIP_NO"].ToString().Trim();
                                }
                                dr_3.Close();

                                
                                sApply_Day = "3"; //===== 3달 기본
                                dDayTemp = Convert.ToDateTime(sETD_ETA.Substring(0, 4) + "-" + sETD_ETA.Substring(4, 2) + "-" + sETD_ETA.Substring(6, 2));
                                sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                                sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                                //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                                sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                                if (int.Parse(sDiff_Day) > 1)
                                    sStatusColor = "red";
                                else
                                    sStatusColor = "white";

                                if (sGubun_IO == "O") sGubun_IO = "E";

                                sResult = f_om_misu_oversea.save_MISU_Oversea(sPartner_ID, sPartner_Name, sDC_No_Full, sETD_ETA, sIss_Date, sBalance_Type, sBal_Fore, sMisu_Contents, sSlip_No, sStatusColor, sF_W_ID, sF_W_Name, "", "", "A", sGubun_IO);
                                //display_Grid_DataSet(iSeq.ToString(), sPartner_ID, sPartner_Name, sDC_No_Full, sIss_Date, sBal_Krw, sMisu_Contents, sSlip_No, sF_W_ID, sF_W_Name, "", "A", sGubun_IO, "");
                                Application.DoEvents();
                                iSeq++;
                            }
                            
                        }
                    }
                    else
                    {
                        
                        sBalance = "";
                        sBalance_Type = "";
                        sBalance_String = f_om_misu_oversea.get_AA_PTN_Sub_Summary(sDC_No, sDC_Seq);
                        if (sBalance_String != "")
                        {
                            sBalance_Split = sBalance_String.Split(new char[] { '/' });
                            sBalance_Type = sBalance_Split[0];
                            sBalance = sBalance_Split[1];

                            if (sGubun_IO == "O") sGubun_IO = "E";

                            if (sBalance != "")
                            {
                                sApply_Day = "3"; //===== 3달 기본
                                dDayTemp = Convert.ToDateTime(sETD_ETA.Substring(0, 4) + "-" + sETD_ETA.Substring(4, 2) + "-" + sETD_ETA.Substring(6, 2));
                                sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                                sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                                //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                                sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                                if (int.Parse(sDiff_Day) > 1)
                                    sStatusColor = "red";
                                else
                                    sStatusColor = "white";

                                sResult = f_om_misu_oversea.save_MISU_Oversea(sPartner_ID, sPartner_Name, sDC_No_Full, sETD_ETA, sIss_Date, sBalance_Type, sBalance, sMisu_Contents, "", sStatusColor, sF_W_ID, sF_W_Name, "", "", "A", sGubun_IO);
                            }
                            //display_Grid_DataSet(iSeq.ToString(), sPartner_ID, sPartner_Name, sDC_No_Full, sIss_Date, sBalance, sMisu_Contents, "", sF_W_ID, sF_W_Name, "", "A", sGubun_IO, "");
                            Application.DoEvents();
                            iSeq++;
                        }

                       
                    }
                    dr_4.Close();
                                     

                    //=====
                    iRow_Count++;
                    lbl_Count.Text = iRow_Count.ToString("#,##0"); Application.DoEvents();
                }
            }
            dr_1.Close();

            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            Application.DoEvents();
            
        }

        private void OceanFreight_Misu()
        {
            //=====
            int iRow_Count = 0;
            string sDate_1, sDate_2, sResult;
            string sMBL_No, sHBL_No;
            string sGubun_MH, sDC_No, sDC_Seq, sPartner_ID, sPartner_Name, sIss_Date;
            string sDC_No_Full, sBal_Fore, sF_W_ID = "", sW_W_ID, sF_W_Name = "", sMisu_Contents;
            string[] sBalance_Split = null;
            string sBalance, sBalance_Type, sSlip_No;
            string sBalance_String, sGubun_IO, sETD_ETA;
            string sApply_Day, sMisu_Day_Temp, sDiff_Day, sStatusColor;
            DateTime dDayTemp;
            //=====
            SqlDataReader dr_1, dr_2, dr_3, dr_4;

            //=====
            sDate_1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate_2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate_1 == "" || sDate_2 == "")
            {
                XtraMessageBox.Show("집계 날짜를 선택해주세요 !!!");
                return;
            }

            //=====
            dr_1 = f_om_misu_oversea.get_SS_Partner(sDate_1, sDate_2);
            if (dr_1 == null) return;

            dr_1 = f_om_misu_oversea.get_SS_Partner(sDate_1, sDate_2);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    iRow_Count++;
                }
            }
            dr_1.Close();
            lbl_Total_Count_2.Text = iRow_Count.ToString("#,##0");

            //=====
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null;
            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();

            Application.DoEvents();

            //=====
            iRow_Count = 0;

            dr_1 = f_om_misu_oversea.get_SS_Partner(sDate_1, sDate_2);
            if (dr_1.HasRows)
            {
                //===== 항공 미수 Data 지우고
                sResult = f_om_misu_oversea.delete_MISU_Oversea("S");

                //=====
                while (dr_1.Read())
                {

                    //=====                    
                    sMBL_No = dr_1["MBL_NO"].ToString().Trim();
                    sHBL_No = dr_1["HBL_NO"].ToString().Trim();
                    sGubun_MH = dr_1["GUBUN_MH"].ToString().Trim();
                    sDC_No = dr_1["DC_REF_NO"].ToString().Trim();
                    sDC_Seq = dr_1["D_SEQ"].ToString().Trim();
                    sPartner_ID = dr_1["PARTNER_ID"].ToString().Trim();
                    sPartner_Name = dr_1["PARTNER_NAME"].ToString().Trim();
                    sETD_ETA = dr_1["ETD_ETA"].ToString().Trim();
                    sIss_Date = dr_1["ISS_DATE"].ToString().Trim();
                    sGubun_IO = dr_1["GUBUN_IO"].ToString().Trim();                   
                    sF_W_ID = dr_1["f_wid"].ToString().Trim();
                    sW_W_ID = dr_1["w_id"].ToString().Trim();
                    sF_W_Name = "";
                    sSlip_No = "";

                    if (sF_W_ID == "")
                        sF_W_ID = sW_W_ID;

                    dr_2 = f_om_misu_oversea.get_CO_User(sF_W_ID);
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        sF_W_Name = dr_2["USER_KNAME"].ToString().Trim();
                    }
                    dr_2.Close();


                    if (sHBL_No == "")
                        sMisu_Contents = sMBL_No ;
                    else
                        sMisu_Contents = sMBL_No + ", " + sHBL_No;

                    if (sDC_No == "")
                        sDC_No_Full = "";
                    else
                        sDC_No_Full = sDC_No + "-" + sDC_Seq;

                    dr_4 = f_om_misu_oversea.get_De_Wi_Body_No_Seq(sDC_No + sDC_Seq);
                    if (dr_4.HasRows)
                    {
                        dr_4.Read();
                        sBal_Fore = double.Parse(dr_4["bal_fore"].ToString()).ToString("#,##0.00");
                        if (sBal_Fore != "0.00")
                        {
                            //===== 전표 번호 가져오기
                            sBalance = "";
                            sBalance_String = f_om_misu_oversea.get_SS_PTN_Sub_Summary(sDC_No, sDC_Seq);
                            if (sBalance_String != "")
                            {
                                sBalance_Split = sBalance_String.Split(new char[] { '/' });
                                sBalance_Type = sBalance_Split[0];
                                sBalance = sBalance_Split[1];
                              
                                //===== 전표 Table 검색
                                if (sBalance_Type == "D")
                                    dr_3 = f_om_misu_oversea.get_Slip_Main(sDC_No + "-" + sDC_Seq, " 'AR' ");
                                else
                                    dr_3 = f_om_misu_oversea.get_Slip_Main(sDC_No + "-" + sDC_Seq, " 'AP' ");

                                if (dr_3.HasRows)
                                {
                                    dr_3.Read();
                                    sSlip_No = dr_3["SLIP_NO"].ToString().Trim();
                                }
                                dr_3.Close();

                                if (sGubun_IO == "O") sGubun_IO = "E";

                                sApply_Day = "3"; //===== 3달 기본
                                dDayTemp = Convert.ToDateTime(sETD_ETA.Substring(0, 4) + "-" + sETD_ETA.Substring(4, 2) + "-" + sETD_ETA.Substring(6, 2));
                                sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                                sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                                //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                                sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                                if (int.Parse(sDiff_Day) > 1)
                                    sStatusColor = "red";
                                else
                                    sStatusColor = "white";

                                sResult = f_om_misu_oversea.save_MISU_Oversea(sPartner_ID, sPartner_Name, sDC_No_Full, sETD_ETA, sIss_Date, sBalance_Type, sBal_Fore, sMisu_Contents, sSlip_No, sStatusColor, sF_W_ID, sF_W_Name, "", "", "S", sGubun_IO);
                                //display_Grid_DataSet(iSeq.ToString(), sPartner_ID, sPartner_Name, sDC_No_Full, sIss_Date, sBal_Krw, sMisu_Contents, sSlip_No, sF_W_ID, sF_W_Name, "", "S", sGubun_IO, "");
                                Application.DoEvents();
                                iSeq++;
                            }
                            
                        }
                    }
                    else
                    {                       
                        sBalance = "";
                        sBalance_String = f_om_misu_oversea.get_SS_PTN_Sub_Summary(sDC_No, sDC_Seq);
                        if (sBalance_String != "")
                        {
                            sBalance_Split = sBalance_String.Split(new char[] { '/' });
                            sBalance_Type = sBalance_Split[0];
                            sBalance = sBalance_Split[1];

                            if (sGubun_IO == "O") sGubun_IO = "E";
                            if (sBalance != "")
                            {
                                sApply_Day = "3"; //===== 3달 기본
                                dDayTemp = Convert.ToDateTime(sETD_ETA.Substring(0, 4) + "-" + sETD_ETA.Substring(4, 2) + "-" + sETD_ETA.Substring(6, 2));
                                sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                                sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                                //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                                sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                                if (int.Parse(sDiff_Day) > 1)
                                    sStatusColor = "red";
                                else
                                    sStatusColor = "white";

                                sResult = f_om_misu_oversea.save_MISU_Oversea(sPartner_ID, sPartner_Name, sDC_No_Full, sETD_ETA, sIss_Date, sBalance_Type, sBalance, sMisu_Contents, "", sStatusColor, sF_W_ID, sF_W_Name, "", "", "S", sGubun_IO);
                            }
                            //display_Grid_DataSet(iSeq.ToString(), sPartner_ID, sPartner_Name, sDC_No_Full, sIss_Date, sBalance, sMisu_Contents, "", sF_W_ID, sF_W_Name, "", "S", sGubun_IO, "");
                            Application.DoEvents();
                            iSeq++;
                        }                        
                    }
                    dr_4.Close();


                    //=====
                    iRow_Count++;
                    lbl_Count_2.Text = iRow_Count.ToString("#,##0"); Application.DoEvents();
                }
            }
            dr_1.Close();

            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            
        }



        private void frmMisu_Oversea_Load(object sender, EventArgs e)
        {
            //=====
            string sDate_1, sImsi_Date, sMonth, sYYYY;        

            //=====
            rad_All_Search.Checked = true;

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

            sDate_1 = DateTime.Today.AddMonths(-1).ToString("yyyy-MM-dd");     
            sDate_1 = sDate_1.Substring(0, 8) + "01";

            dtm_Date_ETDETA_1.Text = sDate_1;
            dtm_Date_ETDETA_2.Text = sImsi_Date;                 

            if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT == "관리팀")
            {
                rad_AR.Checked = true;

                cmd_Misu_Cal.Visible = true;
                cmd_3Month.Visible = true;
                dtm_Date1.Visible = true;
                dtm_Date2.Visible = true;

                lbl_Count.Visible = true;
                lbl_t.Visible = true;
                lbl_Total_Count.Visible = true;
                labelControl45.Visible = true;              

                lbl_Count_2.Visible = true;
                lbl_t_2.Visible = true;
                lbl_Total_Count_2.Visible = true;
                labelControl11.Visible = true;

                chk_ALL_Display.Enabled = true;
            }

            cmd_Search_Click(null, null);
        }

        private void display_Grid_DataSet(string sArg_Seq, string sArg_Ptn_ID, string sArg_Ptn_Name, string sArg_Ref_No, string sArg_ETD_ETA, string sArg_Iss_Date, string sArg_Bal_Krw,
                                          string sArg_Misu_Contents, string sArg_Slip_No, string sArg_Sales_ID, string sArg_Sales_Name, string sArg_R_Confirm, string sArg_Gubun_SA, string sArg_Gubun_IO, string sArg_Status, string sArg_Status_Color)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
            dt_row["seq"] = sArg_Seq;
            dt_row["ptn_id"] = sArg_Ptn_ID;
            dt_row["ptn_name"] = sArg_Ptn_Name;
            dt_row["ref_no"] = sArg_Ref_No;
            dt_row["etd_eta"] = Common.convert_8_DateTime(sArg_ETD_ETA);
            dt_row["iss_date"] = Common.convert_8_DateTime(sArg_Iss_Date);
            if (sArg_Bal_Krw!="")
                dt_row["bal_krw"] = double.Parse(sArg_Bal_Krw);            
            else
                dt_row["bal_krw"] = double.Parse("0");           
            dt_row["misu_contents"] = sArg_Misu_Contents;
            dt_row["slip_No"] = sArg_Slip_No;
            dt_row["sales_id"] = sArg_Sales_ID;
            dt_row["sales_name"] = sArg_Sales_Name;
            dt_row["r_confirm"] = sArg_R_Confirm;
            dt_row["gubun_sa"] = sArg_Gubun_SA;
            dt_row["gubun_io"] = sArg_Gubun_SA + sArg_Gubun_IO;
            dt_row["status"] = sArg_Status;      
            dt_row["status_color"] = sArg_Status_Color;           
          
            _tbl.Rows.Add(dt_row);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            iSeq = 1;

            All_Misu_Search();

            //if (cbo_sa_type.Text == "AIR Freight")
            //    AirFreight_Misu_Search();
            //else
            //    OceanFreight_Misu_Search();
        }

        private void All_Misu_Search()
        {
            string sPtn_ID, sPtn_Name, sRef_No, sIssue_Date, sMisu_Amount, sMisu_Contents, sSlip_No, sStatus, sSales_Name, sR_Confirm, sDisplay, sGubun_SA, sGubun_IO, sSales_ID, sETD_ETA;
            DateTime dDayTemp;
            string sApply_Day, sMisu_Day_Temp, sDiff_Day, sStatusColor, sDebit_Credit, sALL_Display;
            string sDate1, sDate2;
            //=====
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null;
            grd_List_View.ClearColumnsFilter();
            grd_List_View.ClearGrouping();
            grd_List_View.ClearSorting();           

            if (rad_AR.Checked == true)
            {
                sDebit_Credit = "D";
                grd_List_View.Columns[7].Caption = "AR";
                grd_List_View.Columns[10].Caption = "미수상태";     
            }
            else
            {
                sDebit_Credit = "C";
                grd_List_View.Columns[7].Caption = "AP";
                grd_List_View.Columns[10].Caption = "미지급상태";     
            }

            sDate1 = dtm_Date_ETDETA_1.Text.Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date_ETDETA_2.Text.Replace("-", "").Replace("_", "");

            //=====  관리대상 미수 포함 여부
            if (chk_ALL_Display.Checked == true)
                sALL_Display = "Y";
            else
                sALL_Display = "N";

            SqlDataReader dr_1;
            if (rad_All_Search.Checked == true)
                dr_1 = f_om_misu_oversea.get_MISU_Oversea_All(sDebit_Credit, sALL_Display);
            else
                dr_1 = f_om_misu_oversea.get_MISU_Oversea_All(sDebit_Credit, sDate1, sDate2, sALL_Display);
            {
                while (dr_1.Read())
                {
                    sPtn_ID = dr_1["PTN_ID"].ToString().Trim();
                    sPtn_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sRef_No = dr_1["REF_NO"].ToString().Trim();
                    sIssue_Date = dr_1["REF_NO_DATE"].ToString().Trim();
                    sETD_ETA = dr_1["ETD_ETA"].ToString().Trim();
                    sMisu_Amount = dr_1["MISU_AMOUNT"].ToString().Trim();
                    sMisu_Contents = dr_1["MISU_CONTENTS"].ToString().Trim();
                    sSlip_No = dr_1["SLIP_NO"].ToString().Trim();
                    sStatusColor = dr_1["STATUS"].ToString().Trim();

                    if (rad_AR.Checked == true)
                    {
                        if (sStatusColor == "red")
                            sStatus = "악성미수";
                        else if (sStatusColor == "orange")
                            sStatus = "관리대상미수";
                        else
                            sStatus = "정상미수";
                    }
                    else
                    {
                        sStatus = "미지급";
                    }
                    sSales_ID = dr_1["SALES_ID"].ToString().Trim();
                    sSales_Name = dr_1["SALES_NAME"].ToString().Trim();
                    sR_Confirm = dr_1["R_CONFIRM"].ToString().Trim();
                    sDisplay = dr_1["DISPLAY"].ToString().Trim();
                    sGubun_SA = dr_1["GUBUN_SA"].ToString().Trim();
                    sGubun_IO = dr_1["GUBUN_IO"].ToString().Trim();

                    display_Grid_DataSet(iSeq.ToString(), sPtn_ID, sPtn_Name, sRef_No, sETD_ETA, sIssue_Date, sMisu_Amount, sMisu_Contents, sSlip_No, sSales_ID, sSales_Name, sR_Confirm, sGubun_SA, sGubun_IO, sStatus, sStatusColor);
                    Application.DoEvents();
                    iSeq++;
                }
            }
            dr_1.Close();

            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();

            Application.DoEvents();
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
            sDate_1 = "20180101";

            dtm_Date1.Text = sDate_1;
            dtm_Date2.Text = sImsi_Date;
        }

        private void grd_List_View_RowCellStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowCellStyleEventArgs e)
        {
            //=====
            string sStatus_Color, sStatus;

            //=====
            sStatus_Color = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status_color");
            sStatus = grd_List_View.GetRowCellDisplayText(e.RowHandle, "status");

            if (sStatus != "미지급")
            {
                if (e.Column.FieldName == "status")
                {
                    if (sStatus_Color == "red")
                    {
                        e.Appearance.BackColor = Color.Red;
                        e.Appearance.ForeColor = Color.White;
                    }
                    else if (sStatus_Color == "orange")
                    {
                        e.Appearance.BackColor = Color.Orange;
                        e.Appearance.ForeColor = Color.Black;
                    }
                    else
                    {
                        e.Appearance.BackColor = Color.White;
                        e.Appearance.ForeColor = Color.Black;
                    }

                }
            }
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

        private void grd_List_View_CustomDrawRowIndicator(object sender, DevExpress.XtraGrid.Views.Grid.RowIndicatorCustomDrawEventArgs e)
        {
            GridView L_View = sender as GridView;
           
            if (e.RowHandle < 0)
            {
                e.Info.DisplayText = "No";
                e.Info.Appearance.Font = new Font("Segoe UI Semibold", 9);
                e.Info.Appearance.Options.UseFont = true;
                e.Info.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            }
            else
            {
                e.Info.DisplayText = (e.RowHandle + 1).ToString();
                e.Info.Appearance.Font = new Font("Segoe UI Semibold", 9);
                e.Info.Appearance.Options.UseFont = true;
                e.Info.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            }
        }

        private void rad_Period_Search_CheckedChanged(object sender, EventArgs e)
        {
            dtm_Date_ETDETA_1.Enabled = true;
            dtm_Date_ETDETA_2.Enabled = true;
            dtm_Date_ETDETA_1.BackColor = Color.White;
            dtm_Date_ETDETA_2.BackColor = Color.White;
        }

        private void rad_All_Search_CheckedChanged(object sender, EventArgs e)
        {
            dtm_Date_ETDETA_1.Enabled = false;
            dtm_Date_ETDETA_2.Enabled = false;
            dtm_Date_ETDETA_1.BackColor = Color.FromArgb(224, 224, 224);
            dtm_Date_ETDETA_2.BackColor = Color.FromArgb(224, 224, 224);
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sRef_No = "", sField_Name = "", sPtn_ID = "", sPtn_Name = "", sMisu_Amount = "", sR_Confirm = "", sStatus = "", sDeposit_Date = "", sMisu_Date = "";

            //=====
            txt_Ptn_ID.Text = "";
            txt_Ptn_Name.Text = "";
            txt_Ref_No.Text = "";         
            txt_Misu_Amount.Text = "";
          

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            //=====
            if (iRowHandle >= 0)
            {
                sField_Name = grd_List_View.FocusedColumn.FieldName;

                if (sField_Name == "status")
                {
                    //=====
                    sRef_No = grd_List_View.GetRowCellValue(iRowHandle, "ref_no").ToString().Trim();
                    sPtn_ID = grd_List_View.GetRowCellValue(iRowHandle, "ptn_id").ToString().Trim();
                    sPtn_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString().Trim();
                    sMisu_Amount = grd_List_View.GetRowCellValue(iRowHandle, "bal_krw").ToString().Trim();
                    sMisu_Date = grd_List_View.GetRowCellValue(iRowHandle, "etd_eta").ToString().Trim();
                    sStatus = grd_List_View.GetRowCellValue(iRowHandle, "status").ToString().Trim();
                   

                    //=====
                    txt_Ptn_ID.Text = sPtn_ID;
                    txt_Ptn_Name.Text = sPtn_Name;
                    txt_Ref_No.Text = sRef_No;                   
                    txt_Misu_Amount.Text = sMisu_Amount;
                    txt_Misu_Date.Text = sMisu_Date;
                 
                    if (sStatus == "정상미수") rad_Misu_White.Checked = true;
                    if (sStatus == "악성미수") rad_Misu_Red.Checked = true;                                      
                    if (sStatus == "관리대상미수") rad_Misu_Orange.Checked = true;


                    //=====
                    if (Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀")
                    {                       

                        pnl_Status_Management.Location = new Point(328, 183);
                        pnl_Status_Management.Visible = true;
                    }                   
                }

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
            string sResult, sInsert_Update, sStatus, sdeposit_Date, sETD_ETA;
            string sApply_Day, sMisu_Day_Temp, sDiff_Day, sStatusColor;
            DateTime dDayTemp;

            //=====
            SqlDataReader dr_1;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("저장 하시겠습니까...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            dr_1 = f_om_misu_oversea.get_MISU_OVERSEA_Status(txt_Ptn_ID.Text, txt_Ref_No.Text);
            if (dr_1.HasRows)
                sInsert_Update = "UPDATE";
            else
                sInsert_Update = "INSERT";

            dr_1.Close();

          
            //=====
            sStatus = "";

            if (rad_Misu_White.Checked == true) sStatus = "white";         
            if (rad_Misu_Red.Checked == true) sStatus = "red";          
            if (rad_Misu_Orange.Checked == true) sStatus = "orange";
            if (rad_Misu_Reset.Checked == true) sStatus = "초기화";           

            //=====
            if (sStatus == "초기화")
            {
                //===== Status 삭제
                sResult = f_om_misu_oversea.delete_MISU_OVERSEA_Status(txt_Ptn_ID.Text, txt_Ref_No.Text);

                //===== 초기화
                sApply_Day = "3"; //===== 3달 기본
                sETD_ETA = txt_Misu_Date.Text.Trim().Replace("-", "").Replace("_", "");
                dDayTemp = Convert.ToDateTime(sETD_ETA.Substring(0, 4) + "-" + sETD_ETA.Substring(4, 2) + "-" + sETD_ETA.Substring(6, 2));
                sMisu_Day_Temp = dDayTemp.AddMonths(int.Parse(sApply_Day)).ToString("yyyyMMdd");
                sMisu_Day_Temp = sMisu_Day_Temp.Substring(0, 6).ToString() + "01";

                //===== 오늘날짜 - 미수날짜 (1보다 크면 미수일 초과로 악성 미수)
                sDiff_Day = Common.p_Diff_Day(sMisu_Day_Temp, Common.comVarUserDate);
                if (int.Parse(sDiff_Day) > 1)
                    sStatusColor = "red";
                else
                    sStatusColor = "white";

                sResult = f_om_misu_oversea.update_MISU_OVERSEA(txt_Ptn_ID.Text, txt_Ref_No.Text, sStatusColor);
            }
            else if (sStatus == "orange")
            {
                if (sInsert_Update == "INSERT")
                {                                      
                    sResult = f_om_misu_oversea.save_MISU_OVERSEA_Status(txt_Ptn_ID.Text, txt_Ref_No.Text, sStatus);                                       
                    sResult = f_om_misu_oversea.update_MISU_OVERSEA(txt_Ptn_ID.Text, txt_Ref_No.Text, sStatus);                   
                }
                else
                {                    
                    sResult = f_om_misu_oversea.update_MISU_OVERSEA_Status(txt_Ptn_ID.Text, txt_Ref_No.Text, sStatus);                   
                    sResult = f_om_misu_oversea.update_MISU_OVERSEA(txt_Ptn_ID.Text, txt_Ref_No.Text, sStatus);
                }
            }

            //=====
            pnl_Status_Management.Visible = false;
            //=====
            cmd_Search_Click(null, null);
        }



    }
}