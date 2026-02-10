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
    public partial class frmPTN_Select : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();

        string sPort_ID_Cechk = "";
        string sPartner_Name_Cechk = "";

        public frmPTN_Select()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
            Log_CreateTable();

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
            _tbl.Columns.Add("check_none", typeof(string));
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
            //=====
            string sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail;
            string sDest_Code, sDest_Name, sFlogis_Code, sFlogis_Name, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send;

            //=====
            Cursor.Current = Cursors.WaitCursor;                         
            Application.DoEvents();
            _tbl.Clear();
            grd_List.DataSource = null;

            //===== 평가 Log Data 초기화
            txt_Ptn_Name_2.Text = "";
            txt_Dest_Code2.Text = "";           
            grd_List_Log.DataSource = null;
            _tbl_Log.Clear();            
            Application.DoEvents();

                     
            //=====
            SqlDataReader dr_1 = null;

            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body();
          
            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sNation_ID = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
                    sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();

                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();
                    sDest_Name = dr_1["DEST_NAME"].ToString().Trim();
                    sFlogis_Code = dr_1["FLOGIS_CODE"].ToString().Trim();
                    sFlogis_Name = dr_1["FLOGIS_NAME"].ToString().Trim();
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

                    sPIC = dr_1["PIC"].ToString().Trim();
                    sEMail = dr_1["EMAIL"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail, sDest_Code, sDest_Name, sFlogis_Code, sFlogis_Name, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send);
                   
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
           

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_PIC, string sArg_EMail,
                                          string sArg_Dest_Code, string sArg_Dest_Name, string sArg_Flogis_Code, string sArg_Flogis_Name, string sArg_WCA,
                                          string sArg_WPA, string sArg_CQR, string sArg_PFI, string sArg_AA, string sArg_PPL, string sArg_CLN, string sArg_JCNET, string sArg_None,
                                          string sArg_Not_Used, string sArg_Not_Send)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;
            dt_row["ptn_name"] = sArg_PTN_Name;

            dt_row["dest_code"] = sArg_Dest_Code;
            dt_row["dest_name"] = sArg_Dest_Name;
            dt_row["flogis_code"] = sArg_Flogis_Code;
            dt_row["flogis_name"] = sArg_Flogis_Name;
            dt_row["check_wca"] = sArg_WCA;
            dt_row["check_wpa"] = sArg_WPA;
            dt_row["check_cqr"] = sArg_CQR;
            dt_row["check_pfi"] = sArg_PFI;
            dt_row["check_aa"] = sArg_AA;
            dt_row["check_ppl"] = sArg_PPL;
            dt_row["check_cln"] = sArg_CLN;
            dt_row["check_jcnet"] = sArg_JCNET;
            dt_row["check_none"] = sArg_None;
            dt_row["not_used"] = sArg_Not_Used;
            dt_row["not_send"] = sArg_Not_Send;

            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_EMail;

            _tbl.Rows.Add(dt_row);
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

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq, sPTN_Name, sDest_Code;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====

                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                txt_Ptn_Name_2.Text = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sDest_Code = grd_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                txt_Dest_Code2.Text = grd_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();

                //===== Log Data 가져오기
                SqlDataReader dr_1 = null;

                //Common.grid_Clear(grd_List_Log, _tbl_Log);
                grd_List_Log.DataSource = null;
                _tbl_Log.Clear();

                int i = 1;
                dr_1 = f_om_ptn_point_log.get_PTN_Port_Rating_Log(sPTN_Name, sDest_Code);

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