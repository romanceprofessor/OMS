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
    public partial class frmPTN_Rating_Port_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();

        string sPort_ID_Cechk = "";
        string sPartner_Name_Cechk = "";

        public frmPTN_Rating_Port_2()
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
            _tbl.Columns.Add("count_no", typeof(int));
            _tbl.Columns.Add("send_dt", typeof(string));
            _tbl.Columns.Add("send_id", typeof(string));
            _tbl.Columns.Add("send_name", typeof(string));
            _tbl.Columns.Add("send_email", typeof(string));
            _tbl.Columns.Add("receiver_email", typeof(string));
            _tbl.Columns.Add("subject", typeof(string));
            _tbl.Columns.Add("air_pol", typeof(string));
            _tbl.Columns.Add("air_pod", typeof(string));
            _tbl.Columns.Add("sea_pol", typeof(string));
            _tbl.Columns.Add("sea_pod", typeof(string));

            _tbl.Columns.Add("send_no", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("dest_code", typeof(string));

            _tbl.Columns.Add("rating", typeof(string));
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
            //=====
            txt_PTN_Name.Text = "";           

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
            string sDate1, sDate2;
            int iFocus_Row = 0;

            string sSubject = "";
            string sAir_POL = "";
            string sAir_POD = "";
            string sSea_POL = "";
            string sSea_POD = "";           
            string sSend_Name = "";
            string sSend_ID = "";
            string sSend_DT = "";
            string sSend_No, sPartner_Name, sDest_Code, sRating;
            int iCount_No = 1;
            string sChk_Rating;

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();
                       
            if (txt_Send_No.Text == "")
                cmd_New_Click(null, null); 
            Application.DoEvents();
            _tbl.Clear();
            grd_Ptn_List.DataSource = null; 
            Application.DoEvents();

            sDate1 = dtm_Date1.Text.Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Replace("-", "").Replace("_", "");

           
            //=====
            SqlDataReader dr_1 = null;

            if (chk_Rating.Checked == true)
                sChk_Rating = "Y";
            else
                sChk_Rating = "N";

            if(rad_Send_Date.Checked == true)
                dr_1 = f_om_mail_log.get_Mail_Rating(sDate1.Trim(), sDate2.Trim(), sChk_Rating);
            else
                dr_1 = f_om_mail_log.get_Mail_Rating(txt_Send_No.Text.Trim(), sChk_Rating);
               
            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSend_No = dr_1["SEND_NO"].ToString().Trim();
                    sSend_DT = dr_1["SEND_DT"].ToString().Trim();
                    sSend_Name = dr_1["SEND_NAME"].ToString().Trim();
                    sSend_ID = dr_1["SEND_ID"].ToString().Trim();

                    sSubject = dr_1["SUBJECT"].ToString().Trim();

                    sPartner_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();                

                    sAir_POL = dr_1["AIR_POL_CODE"].ToString().Trim();
                    sAir_POD = dr_1["AIR_POD_CODE"].ToString().Trim();
                    sSea_POL = dr_1["SEA_POL_CODE"].ToString().Trim();
                    sSea_POD = dr_1["SEA_POD_CODE"].ToString().Trim();

                    if (dr_1["RATING"].ToString().Trim() == "Y")
                        sRating = "OK";
                    else
                        sRating = "";

                    //=====
                    main_Display_DataSet(iCount_No, sAir_POL, sAir_POD, sSea_POL, sSea_POD, sSend_Name, sSend_ID, sSend_DT, sSend_No, sPartner_Name, sDest_Code, sSubject, sRating);
                    iCount_No++;
                   
                }
            }
            dr_1.Close();
            grd_Ptn_List.DataSource = _tbl;
            grd_Ptn_List_View.RefreshData();
            grd_Ptn_List.RefreshDataSource();


            if (sPort_ID_Cechk != "")
            {
                for (int i = 0; i <= grd_Ptn_List_View.DataRowCount - 1; i++)
                {
                    if (grd_Ptn_List_View.GetRowCellValue(i, "port_id").ToString().Trim() == sPort_ID_Cechk && grd_Ptn_List_View.GetRowCellValue(i, "ptn_name").ToString().Trim() == sPartner_Name_Cechk)
                        iFocus_Row = i;
                }
                sPort_ID_Cechk = "";
                sPartner_Name_Cechk = "";
                grd_Ptn_List_View.FocusedRowHandle = iFocus_Row;
            }
            else
            {
                grd_Ptn_List_View.FocusedRowHandle = 0;
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(int sArg_Count_No, string sArg_Air_POL, string sArg_Air_POD, string sArg_Sea_POL, string sArg_Sea_POD,
                                          string sArg_Send_Name, string sArg_Send_ID, string sArg_Send_DT,
                                          string sArg_Send_No, string sArg_Partner_Name, string sArg_Dest_Code, string sArg_Subject, string sArg_Rating)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
            dt_row["count_no"] = sArg_Count_No;    
            dt_row["air_pol"] = sArg_Air_POL;
            dt_row["air_pod"] = sArg_Air_POD;
            dt_row["sea_pol"] = sArg_Sea_POL;
            dt_row["sea_pod"] = sArg_Sea_POD;
          
            dt_row["send_name"] = sArg_Send_Name;
            dt_row["send_id"] = sArg_Send_ID;

            if (sArg_Send_DT.Length == 8)
                dt_row["send_dt"] = Common.convert_8_DateTime(sArg_Send_DT);
            else
                dt_row["send_dt"] = sArg_Send_DT;

            dt_row["send_no"] = sArg_Send_No;
            dt_row["ptn_name"] = sArg_Partner_Name;
            dt_row["dest_code"] = sArg_Dest_Code;

            dt_row["subject"] = sArg_Subject;

            dt_row["rating"] = sArg_Rating;

            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
            //===== log 파일 조회 날짜 설정
            dtm_Date1.Text = DateTime.Today.AddDays(-7).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Today.AddDays(+2).ToString("yyyy-MM-dd");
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


        private void cmd_Rating_Click(object sender, EventArgs e)
        {
            string sResult = "";
            string sPTN_Name = "";
            string sChk_plus_price = "", sChk_minus_price = "", sChk_plus_trans="", sChk_minus_trans="", sChk_plus_response="", sChk_minus_response="", sChk_plus_account="", sChk_minus_account="";          
            string sScore;
            string sSend_No, sDest_Code, sAir_Pol_Code, sAir_Pod_Code, sSea_Pol_Code, sSea_Pod_Code;

            //===== 평가
            if (chk_plus_price.Checked == true)
                sChk_plus_price = "1";
            else
                sChk_plus_price = "0";
            if (chk_minus_price.Checked == true)
                sChk_minus_price = "1";
            else
                sChk_minus_price = "0";
            if (chk_plus_trans.Checked == true)
                sChk_plus_trans = "1";
            else
                sChk_plus_trans = "0";
            if (chk_minus_trans.Checked == true)
                sChk_minus_trans = "1";
            else
                sChk_minus_trans = "0";
            if (chk_plus_response.Checked == true)
                sChk_plus_response = "1";
            else
                sChk_plus_response = "0";
            if (chk_minus_response.Checked == true)
                sChk_minus_response = "1";
            else
                sChk_minus_response = "0";
            if (chk_plus_account.Checked == true)
                sChk_plus_account = "1";
            else
                sChk_plus_account = "0";
            if (chk_minus_account.Checked == true)
                sChk_minus_account = "1";
            else
                sChk_minus_account = "0";

            //===== 점수 계산
            sScore = ((int.Parse(sChk_plus_price) + int.Parse(sChk_plus_trans) + int.Parse(sChk_plus_response) + int.Parse(sChk_plus_account)) - (int.Parse(sChk_minus_price) + int.Parse(sChk_minus_trans) + int.Parse(sChk_minus_response) + int.Parse(sChk_minus_account))).ToString();
            

            if (txt_Send_ID.Text.Trim() != Common.comVarUserID)
            {
                XtraMessageBox.Show("Log history sent by other users cannot be rating...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;            
            }

            //if(txt_Air_Pol_Code.Text.Trim() =="" && txt_Air_Pod_Code.Text.Trim() =="" && txt_Sea_Pol_Code.Text.Trim() =="" && txt_Sea_Pod_Code.Text.Trim() =="")
            //{
            //    XtraMessageBox.Show("AIR POL, AIR POD, SEA POL, SEA POD 자료중 \n하나라도 존재해야 평가 반영이 가능합니다! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    return;  
            //}

            if (txt_Rating.Text.Trim()=="OK")
            {
                XtraMessageBox.Show("You have already rated...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (sChk_plus_price == "0" && sChk_minus_price == "0" && sChk_plus_trans == "0" && sChk_minus_trans == "0" &&
                sChk_plus_response == "0" && sChk_minus_response == "0" && sChk_plus_account == "0" && sChk_minus_account == "0")
            {
                XtraMessageBox.Show("No rating item exists...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (txt_Send_No.Text.Trim() == "")
            {
                XtraMessageBox.Show("Send No is required...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (txt_PTN_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Partner Name is required...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            SqlDataReader dr_1 = null;

            DialogResult sYesNo = XtraMessageBox.Show("운송 평가를 반영하시겠습니까...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 운송 평가 후 돌아올 위치 기억
         
            sPartner_Name_Cechk = txt_PTN_Name.Text.Trim();
            
            //=====
            sSend_No = txt_Send_No.Text.Trim();
            sPTN_Name = txt_PTN_Name.Text.Trim();
            sDest_Code = txt_Dest_Code.Text.Trim();

            sAir_Pol_Code = txt_Air_Pol_Code.Text.Trim();
            sAir_Pod_Code = txt_Air_Pod_Code.Text.Trim();
            sSea_Pol_Code = txt_Sea_Pol_Code.Text.Trim();
            sSea_Pod_Code = txt_Sea_Pod_Code.Text.Trim();

            

            
            //=====
            if (sChk_plus_price == "1" || sChk_minus_price == "1" || sChk_plus_trans == "1" || sChk_minus_trans == "1" ||
                sChk_plus_response == "1" || sChk_minus_response == "1" || sChk_plus_account == "1" || sChk_minus_account == "1")
            {
                sResult = f_om_ptn_point_log.save_PTN_Port_Rating_Log(sSend_No, sPTN_Name, sDest_Code, sChk_plus_price, sChk_minus_price, sChk_plus_trans, sChk_minus_trans,
                                                                sChk_plus_response, sChk_minus_response, sChk_plus_account, sChk_minus_account, sScore, 
                                                                sAir_Pol_Code, sAir_Pod_Code, sSea_Pol_Code, sSea_Pod_Code, memo_Data.Text);


                //===== 업데이트 
                dr_1 = f_om_mail_log.get_Mail_Log_Rating(sSend_No, sPTN_Name);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====                                                                                                 
                        sResult = f_om_mail_log.update_Mail_Port_Log(sSend_No, dr_1["receiver_email"].ToString().Trim());
                    }
                }
                dr_1.Close();

            }

                        

            //===== 운송 평가 자료 초기화
            chk_plus_price.Checked = false;
            chk_minus_price.Checked = false;
            chk_plus_trans.Checked = false;
            chk_minus_trans.Checked = false;
            chk_plus_response.Checked = false;
            chk_minus_response.Checked = false;
            chk_plus_account.Checked = false;
            chk_minus_account.Checked = false;
            
            memo_Data.Text = "";
          

            //=====
            cmd_Search_Click(null, null);

            //=====
            grd_Ptn_List_View_Click(null, null);
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_PTN_Name.Text = "";
            txt_Ptn_Name_2.Text = "";
            txt_Send_No.Text = "";
            txt_Dest_Code.Text = "";
            txt_Dest_Code2.Text = "";            
            _tbl.Clear();
            _tbl_Log.Clear();
        }

        private void rad_Air_CheckedChanged(object sender, EventArgs e)
        {
            cmd_New_Click(null, null); 
        }

        private void rad_Sea_CheckedChanged(object sender, EventArgs e)
        {
            cmd_New_Click(null, null); 
        }

        private void grd_Ptn_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSeq;
            
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            iRowHandle = grd_Ptn_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                txt_Send_No.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "send_no").ToString();
                txt_PTN_Name.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                txt_Ptn_Name_2.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                txt_Dest_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                txt_Dest_Code2.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();

                txt_Air_Pol_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pol").ToString();
                txt_Air_Pod_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "air_pod").ToString();
                txt_Sea_Pol_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pol").ToString();
                txt_Sea_Pod_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "sea_pod").ToString();

                txt_Rating.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "rating").ToString();
                txt_Send_ID.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "send_id").ToString();

                //===== Log Data 가져오기
                SqlDataReader dr_1 = null;

                //Common.grid_Clear(grd_List_Log, _tbl_Log);
                grd_List_Log.DataSource = null;
                _tbl_Log.Clear();

                int i = 1;
                dr_1 = f_om_ptn_point_log.get_PTN_Port_Rating_Log(txt_PTN_Name.Text, txt_Dest_Code.Text, txt_Air_Pol_Code.Text, txt_Air_Pod_Code.Text, txt_Sea_Pol_Code.Text, txt_Sea_Pod_Code.Text);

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