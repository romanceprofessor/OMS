using System;
using System.Data;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraEditors;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.Form;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using System.Text.RegularExpressions;

namespace OMS.Form
{
    public partial class frmPTN_Select_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();

        DataTable _tbl_Mail_Log = new DataTable();

        string sPort_ID_Cechk = "";
        string sPartner_Name_Cechk = "";

        public frmPTN_Select_2()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
            Log_CreateTable();
            CreateTable_Mail_Log();

        }

        private void CreateTable()
        {
            
            //=====           
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));

            _tbl.Columns.Add("dest_code", typeof(string));
            _tbl.Columns.Add("dest_name", typeof(string));
            _tbl.Columns.Add("flogis_code", typeof(string));
            _tbl.Columns.Add("flogis_name", typeof(string));
            _tbl.Columns.Add("check_wca", typeof(string));
            _tbl.Columns.Add("check_wpa", typeof(string));
            _tbl.Columns.Add("check_cqr", typeof(string));
            _tbl.Columns.Add("check_pfi", typeof(string));
            _tbl.Columns.Add("check_aa", typeof(string));
            _tbl.Columns.Add("check_ppl", typeof(string));
            _tbl.Columns.Add("check_cln", typeof(string));
            _tbl.Columns.Add("check_jcnet", typeof(string));            
            _tbl.Columns.Add("not_used", typeof(string));
            _tbl.Columns.Add("not_send", typeof(string));

            _tbl.Columns.Add("pic", typeof(string));
            _tbl.Columns.Add("email", typeof(string));
        }

        private void Log_CreateTable()
        {
            //=====
            _tbl_Log.Columns.Add("seq", typeof(string));
            _tbl_Log.Columns.Add("send_no", typeof(string));
            _tbl_Log.Columns.Add("w_dt", typeof(string));
            _tbl_Log.Columns.Add("w_id", typeof(string));
            _tbl_Log.Columns.Add("plus_price", typeof(int));
            _tbl_Log.Columns.Add("minus_price", typeof(int));
            _tbl_Log.Columns.Add("plus_trans", typeof(int));
            _tbl_Log.Columns.Add("minus_trans", typeof(int));
            _tbl_Log.Columns.Add("plus_response", typeof(int));
            _tbl_Log.Columns.Add("minus_response", typeof(int));
            _tbl_Log.Columns.Add("plus_account", typeof(int));
            _tbl_Log.Columns.Add("minus_account", typeof(int));
            _tbl_Log.Columns.Add("rating", typeof(int));
            _tbl_Log.Columns.Add("memo", typeof(string));
            _tbl_Log.Columns.Add("air_pol", typeof(string));
            _tbl_Log.Columns.Add("air_pod", typeof(string));
            _tbl_Log.Columns.Add("sea_pol", typeof(string));
            _tbl_Log.Columns.Add("sea_pod", typeof(string));
        }

        private void CreateTable_Mail_Log()
        {
            //=====
            _tbl_Mail_Log.Columns.Add("count_no", typeof(int));          
            _tbl_Mail_Log.Columns.Add("air_pol", typeof(string));
            _tbl_Mail_Log.Columns.Add("air_pod", typeof(string));
            _tbl_Mail_Log.Columns.Add("sea_pol", typeof(string));
            _tbl_Mail_Log.Columns.Add("sea_pod", typeof(string));         
            _tbl_Mail_Log.Columns.Add("ptn_name", typeof(string));
            _tbl_Mail_Log.Columns.Add("dest_code", typeof(string));
            _tbl_Mail_Log.Columns.Add("point_sum", typeof(int));

            _tbl_Mail_Log.Columns.Add("point_price", typeof(int));
            _tbl_Mail_Log.Columns.Add("point_trans", typeof(int));
            _tbl_Mail_Log.Columns.Add("point_response", typeof(int));
            _tbl_Mail_Log.Columns.Add("point_account", typeof(int));

            _tbl_Mail_Log.Columns.Add("flogis_code", typeof(string));
            _tbl_Mail_Log.Columns.Add("flogis_name", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_wca", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_wpa", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_cqr", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_pfi", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_aa", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_ppl", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_cln", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_jcnet", typeof(string));
            _tbl_Mail_Log.Columns.Add("check_none", typeof(string));
            _tbl_Mail_Log.Columns.Add("not_used", typeof(string));
            _tbl_Mail_Log.Columns.Add("not_send", typeof(string));

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Clear_Click(object sender, EventArgs e)
        {            
            Application.DoEvents();
        }

       
        
        //===== 이메일 주소 체크
        public bool IsValidEmail(string email)
        {
            //bool valid = Regex.IsMatch(email, @"[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?\.)+[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?");
            //return valid;

            Regex regex = new Regex(@"^([0-9a-zA-Z]+)@([0-9a-zA-Z]+)(\.[0-9a-zA-Z]+){1,}$");             
 
            return regex.IsMatch(email);
        }

       

        public void cmd_Search_Click(object sender, EventArgs e)
        {
            
            string sAir_POL = "";
            string sAir_POD = "";
            string sSea_POL = "";
            string sSea_POD = "";
            string sPartner_Name = "";
            string sDest_Code = "";
            int iCount_No = 0;
            int iPlus_Price, iMinus_Price, iPlus_Trans, iMinus_Trans, iPlus_Response, iMinus_Response, iPlus_Account, iMinus_Account, iPoint_Sum;
            string sFlogis_Code, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send;
            int iPoint_Price, iPoint_Trans, iPoint_Response, iPoint_Account;

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();
            _tbl_Mail_Log.Clear();

            //===== 평가 Log Data 초기화
            txt_Ptn_Name.Text = "";
            txt_Dest_Code.Text = "";
            txt_Air_POL.Text = "";
            txt_Air_POD.Text = "";
            txt_Sea_POL.Text = "";
            txt_Sea_POD.Text = "";
            grd_List_Log.DataSource = null;
            _tbl_Log.Clear();
            Application.DoEvents();

            SqlDataReader dr_1 = null, dr_2 = null;
            dr_1 = f_om_mail_log.get_Partner_Select();
            iCount_No = 1;
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                 
                    sPartner_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();                  
                    sAir_POL = dr_1["AIR_POL_CODE"].ToString().Trim();
                    sAir_POD = dr_1["AIR_POD_CODE"].ToString().Trim();
                    sSea_POL = dr_1["SEA_POL_CODE"].ToString().Trim();
                    sSea_POD = dr_1["SEA_POD_CODE"].ToString().Trim();
                    
                    sFlogis_Code = dr_1["FLOGIS_CODE"].ToString().Trim();                    
                    sWCA = dr_1["CHECK_WCA"].ToString().Trim();
                    sWPA = dr_1["CHECK_WPA"].ToString().Trim();
                    sCQR = dr_1["CHECK_CQR"].ToString().Trim();
                    sPFI = dr_1["CHECK_PFI"].ToString().Trim();
                    sAA = dr_1["CHECK_AA"].ToString().Trim();
                    sPPL = dr_1["CHECK_PPL"].ToString().Trim();
                    sCLN = dr_1["CHECK_CLN"].ToString().Trim();
                    sJCNET = dr_1["CHECK_JCNET"].ToString().Trim();

                    if (sWCA != "Y" && sWPA != "Y" && sCQR != "Y" && sPFI != "Y" && sAA != "Y" && sPPL != "Y" && sCLN != "Y" && sJCNET != "Y")
                        sNone = "Y";
                    else
                        sNone = "";

                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();
                    sNot_Send = dr_1["NOT_SEND"].ToString().Trim();

                    iPoint_Price = 0; 
                    iPoint_Trans = 0;
                    iPoint_Response = 0;
                    iPoint_Account = 0;
                    iPoint_Sum = 0;
                    
                    dr_2 = f_om_ptn_point_log.get_PTN_Point_Log(sPartner_Name, sDest_Code, sAir_POL, sAir_POD, sSea_POL, sSea_POD);
                    if (dr_2.HasRows)
                    {
                        while (dr_2.Read())
                        {                            
                            iPlus_Price = int.Parse(dr_2["PLUS_PRICE"].ToString().Trim());
                            iMinus_Price = int.Parse(dr_2["MINUS_PRICE"].ToString().Trim());
                            iPlus_Trans = int.Parse(dr_2["PLUS_TRANS"].ToString().Trim());
                            iMinus_Trans = int.Parse(dr_2["MINUS_TRANS"].ToString().Trim());
                            iPlus_Response = int.Parse(dr_2["PLUS_RESPONSE"].ToString().Trim());
                            iMinus_Response = int.Parse(dr_2["MINUS_RESPONSE"].ToString().Trim());
                            iPlus_Account = int.Parse(dr_2["PLUS_ACCOUNT"].ToString().Trim());
                            iMinus_Account = int.Parse(dr_2["MINUS_ACCOUNT"].ToString().Trim());

                            iPoint_Price = iPoint_Price + iPlus_Price - iMinus_Price;
                            iPoint_Trans = iPoint_Trans + iPlus_Trans - iMinus_Trans;
                            iPoint_Response = iPoint_Response + iPlus_Response - iMinus_Response;
                            iPoint_Account = iPoint_Account + iPlus_Account - iMinus_Account;
                            iPoint_Sum = iPoint_Sum + iPlus_Price + iPlus_Trans + iPlus_Response + iPlus_Account - iMinus_Price - iMinus_Trans - iMinus_Response - iMinus_Account;
                        }
                    }
                    dr_2.Close();

                    //=====
                    main_Display_DataSet(iCount_No, sAir_POL, sAir_POD, sSea_POL, sSea_POD, sPartner_Name, sDest_Code,
                                          sFlogis_Code, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, iPoint_Price, iPoint_Trans, iPoint_Response, iPoint_Account, iPoint_Sum);
                    iCount_No++;
                }
            }
            dr_1.Close();
            grd_Ptn_List.DataSource = _tbl_Mail_Log;
            grd_Ptn_List_View.RefreshData();
            grd_Ptn_List.RefreshDataSource();
            grd_Ptn_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(int sArg_Count_No, string sArg_Air_POL, string sArg_Air_POD, string sArg_Sea_POL, string sArg_Sea_POD, string sArg_Partner_Name, string sArg_Dest_Code,
                                          string sArg_Flogis_Code, string sArg_WCA, string sArg_WPA, string sArg_CQR, string sArg_PFI, string sArg_AA, string sArg_PPL, string sArg_CLN, string sArg_JCNET, string sArg_sNone,
                                          string sArg_Not_Used, string sArg_Not_Send, int sArg_Point_Price, int sArg_Point_Trans, int sArg_Point_Response, int sArg_Point_Account, int sArg_Point_Sum)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Log.NewRow();
            dt_row["count_no"] = sArg_Count_No;            
            dt_row["air_pol"] = sArg_Air_POL;
            dt_row["air_pod"] = sArg_Air_POD;
            dt_row["sea_pol"] = sArg_Sea_POL;
            dt_row["sea_pod"] = sArg_Sea_POD;           
            dt_row["ptn_name"] = sArg_Partner_Name;
            dt_row["dest_code"] = sArg_Dest_Code;
            dt_row["point_price"] = sArg_Point_Price;
            dt_row["point_trans"] = sArg_Point_Trans;
            dt_row["point_response"] = sArg_Point_Response;
            dt_row["point_account"] = sArg_Point_Account;
            dt_row["point_sum"] = sArg_Point_Sum;

            dt_row["flogis_code"] = sArg_Flogis_Code;
            dt_row["check_wca"] = sArg_WCA;
            dt_row["check_wpa"] = sArg_WPA;
            dt_row["check_cqr"] = sArg_CQR;
            dt_row["check_pfi"] = sArg_PFI;
            dt_row["check_aa"] = sArg_AA;
            dt_row["check_ppl"] = sArg_PPL;
            dt_row["check_cln"] = sArg_CLN;
            dt_row["check_jcnet"] = sArg_JCNET;
            dt_row["check_none"] = sArg_sNone;
            dt_row["not_used"] = sArg_Not_Used;
            dt_row["not_send"] = sArg_Not_Send;

            _tbl_Mail_Log.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
          
        }             

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();    
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ NATION CODE ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_ENAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ AIR PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SEA PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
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
               // case "[ NATION CODE ]": { pop_Nation_ID.Text = sCode; break; }
               // case "[ CUSTOMER CODE ]": { pop_Customer_ID.Text = sCode; break; }               
                
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }
      
        private void cmd_New_Click(object sender, EventArgs e)
        {
                         
            _tbl.Clear();
            _tbl_Log.Clear();
        }

        private void grd_Ptn_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq;
            string sPTN_Name, sDest_Code, sAir_POL, sAir_POD, sSea_POL, sSea_POD;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            
            //=====
            iRowHandle = grd_Ptn_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                
                sPTN_Name = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sDest_Code = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                sAir_POL = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pol").ToString();
                sAir_POD = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pod").ToString();
                sSea_POL = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pol").ToString();
                sSea_POD = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pod").ToString();


                txt_Ptn_Name.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();                
                txt_Dest_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                txt_Air_POL.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pol").ToString();
                txt_Air_POD.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pod").ToString();
                txt_Sea_POL.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pol").ToString();
                txt_Sea_POD.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pod").ToString();
             
                //===== Log Data 가져오기
                SqlDataReader dr_1 = null;

                //Common.grid_Clear(grd_List_Log, _tbl_Log);
                grd_List_Log.DataSource = null;
                _tbl_Log.Clear();

                int i = 1;
                dr_1 = f_om_ptn_point_log.get_PTN_Point_Log(sPTN_Name, sDest_Code, sAir_POL, sAir_POD, sSea_POL, sSea_POD);

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        DataRow dt_row = null;
                        dt_row = _tbl_Log.NewRow();

                        sSeq = (i++).ToString();
                        dt_row["seq"] = Int32.Parse(sSeq).ToString("00");
                        dt_row["send_no"] = dr_1["send_no"].ToString();
                        dt_row["w_dt"] = Common.convert_8_DateTime(dr_1["w_dt"].ToString());
                        dt_row["w_id"] = dr_1["w_id"].ToString();

                        dt_row["air_pol"] = dr_1["air_pol_code"].ToString();
                        dt_row["air_pod"] = dr_1["air_pod_code"].ToString();
                        dt_row["sea_pol"] = dr_1["sea_pol_code"].ToString();
                        dt_row["sea_pod"] = dr_1["sea_pod_code"].ToString();

                        if (dr_1["plus_price"].ToString().Trim() == "")
                            dt_row["plus_price"] = 0;
                        else
                            dt_row["plus_price"] = double.Parse(dr_1["plus_price"].ToString());

                        if (dr_1["minus_price"].ToString().Trim() == "")
                            dt_row["minus_price"] = 0;
                        else
                            dt_row["minus_price"] = double.Parse(dr_1["minus_price"].ToString());

                        if (dr_1["plus_trans"].ToString().Trim() == "")
                            dt_row["plus_trans"] = 0;
                        else
                            dt_row["plus_trans"] = double.Parse(dr_1["plus_trans"].ToString());

                        if (dr_1["minus_trans"].ToString().Trim() == "")
                            dt_row["minus_trans"] = 0;
                        else
                            dt_row["minus_trans"] = double.Parse(dr_1["minus_trans"].ToString());

                        if (dr_1["plus_response"].ToString().Trim() == "")
                            dt_row["plus_response"] = 0;
                        else
                            dt_row["plus_response"] = double.Parse(dr_1["plus_response"].ToString());

                        if (dr_1["minus_response"].ToString().Trim() == "")
                            dt_row["minus_response"] = 0;
                        else
                            dt_row["minus_response"] = double.Parse(dr_1["minus_response"].ToString());

                        if (dr_1["plus_account"].ToString().Trim() == "")
                            dt_row["plus_account"] = 0;
                        else
                            dt_row["plus_account"] = double.Parse(dr_1["plus_account"].ToString());

                        if (dr_1["minus_account"].ToString().Trim() == "")
                            dt_row["minus_account"] = 0;
                        else
                            dt_row["minus_account"] = double.Parse(dr_1["minus_account"].ToString());

                        if (dr_1["score"].ToString().Trim() == "")
                            dt_row["rating"] = 0;
                        else
                            dt_row["rating"] = double.Parse(dr_1["score"].ToString());

                        dt_row["memo"] = dr_1["memo"].ToString().Trim();

                        _tbl_Log.Rows.Add(dt_row);

                    }
                }
                dr_1.Close();

                grd_List_Log.DataSource = _tbl_Log;
                grd_List_Log_View.RefreshData();
                grd_List_Log.RefreshDataSource();

                grd_List_Log_View.FocusedRowHandle = 0;

            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }       

        

                 

        
    }
}