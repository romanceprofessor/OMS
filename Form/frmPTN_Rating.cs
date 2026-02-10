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
    public partial class frmPTN_Rating : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
       

        public frmPTN_Rating()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
           

        }

        private void CreateTable()
        {
            //=====
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("flogis_id", typeof(string));
            _tbl.Columns.Add("flogis_ename", typeof(string));
            _tbl.Columns.Add("air_point", typeof(string));
            _tbl.Columns.Add("sea_point", typeof(string));
            _tbl.Columns.Add("air_basic_point", typeof(string));
            _tbl.Columns.Add("sea_basic_point", typeof(string));
            _tbl.Columns.Add("not_used", typeof(string));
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
            pop_Nation_ID.Text = ""; txt_Nation_Name.Text = "";           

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

       

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSearch_Condition = "ALL";
            string sNation_ID, sNation_Name, sPTN_Name, sPIC;
            string sFlogis_ID, sFlogis_Ename, sAir_Point, sSea_Point, sNot_Used;
            string sAir_Basic_Point, sSea_Basic_Point;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl.Clear(); Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            //=====
            if (txt_PTN_Name.Text.Trim() != "" && pop_Nation_ID.Text.Trim() == "") sSearch_Condition = "Partner Name";
            if (txt_PTN_Name.Text.Trim() == "" && pop_Nation_ID.Text.Trim() != "") sSearch_Condition = "Nation ID";
            if (txt_PTN_Name.Text.Trim() != "" && pop_Nation_ID.Text.Trim() != "") sSearch_Condition = "Partner_Nation";

            //=====
            SqlDataReader dr_1 = null;

            if (sSearch_Condition == "ALL") dr_1 = f_om_ptn_main.get_PTN_Main();
            if (sSearch_Condition == "Partner Name") dr_1 = f_om_ptn_main.get_PTN_Main(txt_PTN_Name.Text.Trim());
            if (sSearch_Condition == "Nation ID") dr_1 = f_om_ptn_main.get_PTN_Main_Nation(pop_Nation_ID.Text.Trim());
            if (sSearch_Condition == "Partner_Nation") dr_1 = f_om_ptn_main.get_PTN_Main(txt_PTN_Name.Text.Trim(), pop_Nation_ID.Text.Trim());

            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sNation_ID = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
                    sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();

                    sFlogis_ID = dr_1["FLOGIS_ID"].ToString().Trim();
                    sFlogis_Ename = dr_1["FLOGIS_ENAME"].ToString().Trim();
                    sAir_Point = dr_1["AIR_POINT"].ToString().Trim();
                    sSea_Point = dr_1["SEA_POINT"].ToString().Trim();
                    sAir_Basic_Point = dr_1["AIR_BASIC_POINT"].ToString().Trim();
                    sSea_Basic_Point = dr_1["SEA_BASIC_POINT"].ToString().Trim();

                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sFlogis_ID, sFlogis_Ename, sAir_Point, sSea_Point, sAir_Basic_Point, sSea_Basic_Point, sNot_Used);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_Flogis_ID, string sArg_Flogis_Ename,
                                          string sArg_Air_Point, string sArg_Sea_Point, string sArg_Air_Basic_Point, string sArg_Sea_Basic_Point, string sArg_Not_Used)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;
            dt_row["ptn_name"] = sArg_PTN_Name;
            dt_row["flogis_id"] = sArg_Flogis_ID;
            dt_row["flogis_ename"] = sArg_Flogis_Ename;
            dt_row["air_point"] = sArg_Air_Point;
            dt_row["sea_point"] = sArg_Sea_Point;
            dt_row["air_basic_point"] = sArg_Air_Basic_Point;
            dt_row["sea_basic_point"] = sArg_Sea_Basic_Point;
            if (sArg_Not_Used == "Y")
                dt_row["not_used"] = "사용중지";

            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
           
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sFlogis_ID = "", sFlogis_Name = "";
            string sPIC = "", sEmail = "", sSeq = "", sAir_Basic_Point = "", sSea_Basic_Point = "";
            string sAirport_ID = "", sAirport_Name = "", sSeaport_ID = "", sSeaport_Name = "", sNot_used = "", sAir_Point = "", sSea_Point = "";
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            cmd_Clear_Click(null, null);

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                txt_PTN_Name.Properties.ReadOnly = true;

                sNation_ID = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString();
                sNation_Name = grd_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString();
                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sFlogis_ID = grd_List_View.GetRowCellValue(iRowHandle, "flogis_id").ToString();
                sFlogis_Name = grd_List_View.GetRowCellValue(iRowHandle, "flogis_ename").ToString();
                sAir_Basic_Point = grd_List_View.GetRowCellValue(iRowHandle, "air_basic_point").ToString();
                sSea_Basic_Point = grd_List_View.GetRowCellValue(iRowHandle, "sea_basic_point").ToString();
                sAir_Point = grd_List_View.GetRowCellValue(iRowHandle, "air_point").ToString();
                sSea_Point = grd_List_View.GetRowCellValue(iRowHandle, "sea_point").ToString();
                sNot_used = grd_List_View.GetRowCellValue(iRowHandle, "not_used").ToString();

                if (sNot_used == "사용중지")
                    chk_Not_Used.Checked = true;
                else
                    chk_Not_Used.Checked = false;


                txt_PTN_Name.Text = sPTN_Name;
                pop_Nation_ID.Text = sNation_ID;
                txt_Nation_Name.Text = sNation_Name;
                pop_Customer_ID.Text = sFlogis_ID;
                txt_Customer_Name.Text = sFlogis_Name;
                txt_Air_Basic_Point.Text = sAir_Basic_Point;
                txt_Sea_Basic_Point.Text = sSea_Basic_Point;
                txt_Air_Point.Text = sAir_Point;
                txt_Sea_Point.Text = sSea_Point;            
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_Nation_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Nation_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();
            
            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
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
                case "[ NATION CODE ]": { pop_Nation_ID.Text = sCode; break; }
                case "[ CUSTOMER CODE ]": { pop_Customer_ID.Text = sCode; break; }               
                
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

        private void pop_Nation_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Nation_ID.Text.Trim() == "")
            {
                txt_Nation_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_nation.get_Nation_1(pop_Nation_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Nation_Name.Text = dr_1["NATION_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Nation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Nation_ID.Text = "";
                txt_Nation_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Customer_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Customer_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Customer_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Customer_ID.Text.Trim() == "")
            {
                txt_Customer_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_customer.get_Customer_1(pop_Customer_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Customer_Name.Text = dr_1["CUST_ENAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Customer_ID.Text = "";
                txt_Customer_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Customer_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer_Liner("P");

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Rating_Click(object sender, EventArgs e)
        {
            string sResult = "";
            string sPTN_Name = "";
            string sChk_air_plus_price = "", sChk_air_minus_price = "", sChk_air_plus_trans="", sChk_air_minus_trans="", sChk_air_plus_response="", sChk_air_minus_response="", sChk_air_plus_account="", sChk_air_minus_account="";
            string sChk_sea_plus_price = "", sChk_sea_minus_price = "", sChk_sea_plus_trans = "", sChk_sea_minus_trans = "", sChk_sea_plus_response = "", sChk_sea_minus_response = "", sChk_sea_plus_account = "", sChk_sea_minus_account = "";
            int iAir_Rating_Point = 0, iAir_Rating_Total_Point = 0;
            int iSea_Rating_Point = 0, iSea_Rating_Total_Point = 0;

            //=====
            SqlDataReader dr_1 = null;

            DialogResult sYesNo = XtraMessageBox.Show("운송 평가를 반영하시겠습니까...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            sPTN_Name = txt_PTN_Name.Text.Trim();

            //===== 항공 평가
            if(chk_air_plus_price.Checked == true)
                sChk_air_plus_price = "1";
            if(chk_air_minus_price.Checked == true)
                sChk_air_minus_price = "1";
            if(chk_air_plus_trans.Checked == true)
                sChk_air_plus_trans = "1";
            if(chk_air_minus_trans.Checked == true)
                sChk_air_minus_trans = "1";
            if(chk_air_plus_response.Checked == true)
                sChk_air_plus_response = "1";
            if(chk_air_minus_response.Checked == true)
                sChk_air_minus_response = "1";
            if(chk_air_plus_account.Checked == true)
                sChk_air_plus_account = "1";
            if(chk_air_minus_account.Checked == true)
                sChk_air_minus_account = "1";

            //=====
            if (sChk_air_plus_price == "1" || sChk_air_minus_price == "1" || sChk_air_plus_trans == "1" || sChk_air_minus_trans == "1" ||
                sChk_air_plus_response == "1" || sChk_air_minus_response == "1" || sChk_air_plus_account == "1" || sChk_air_minus_account == "1")
            {
                sResult = f_om_ptn_point_log.save_PTN_Point_Log(sPTN_Name, "A", sChk_air_plus_price, sChk_air_minus_price, sChk_air_plus_trans, sChk_air_minus_trans,
                                                                sChk_air_plus_response, sChk_air_minus_response, sChk_air_plus_account, sChk_air_minus_account, memo_Data.Text);
            }

            //===== 해상 평가
            if (chk_sea_plus_price.Checked == true)
                sChk_sea_plus_price = "1";
            if (chk_sea_minus_price.Checked == true)
                sChk_sea_minus_price = "1";
            if (chk_sea_plus_trans.Checked == true)
                sChk_sea_plus_trans = "1";
            if (chk_sea_minus_trans.Checked == true)
                sChk_sea_minus_trans = "1";
            if (chk_sea_plus_response.Checked == true)
                sChk_sea_plus_response = "1";
            if (chk_sea_minus_response.Checked == true)
                sChk_sea_minus_response = "1";
            if (chk_sea_plus_account.Checked == true)
                sChk_sea_plus_account = "1";
            if (chk_sea_minus_account.Checked == true)
                sChk_sea_minus_account = "1";

            //=====
            if (sChk_sea_plus_price == "1" || sChk_sea_minus_price == "1" || sChk_sea_plus_trans == "1" || sChk_sea_minus_trans == "1" ||
                sChk_sea_plus_response == "1" || sChk_sea_minus_response == "1" || sChk_sea_plus_account == "1" || sChk_sea_minus_account == "1")
            {
                sResult = f_om_ptn_point_log.save_PTN_Point_Log(sPTN_Name, "S", sChk_sea_plus_price, sChk_sea_minus_price, sChk_sea_plus_trans, sChk_sea_minus_trans,
                                                                sChk_sea_plus_response, sChk_sea_minus_response, sChk_sea_plus_account, sChk_sea_minus_account, memo_Data.Text);
            }


            //===== 항공 운송 평가 재계산
            iAir_Rating_Point = 0;
            dr_1 = f_om_ptn_point_log.get_PTN_Point_Log(txt_PTN_Name.Text.Trim(), "A");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    if (dr_1["plus_price"].ToString().Trim() == "1")
                        iAir_Rating_Point++;
                    if (dr_1["plus_trans"].ToString().Trim() == "1")
                        iAir_Rating_Point++;
                    if (dr_1["plus_response"].ToString().Trim() == "1")
                        iAir_Rating_Point++;
                    if (dr_1["plus_account"].ToString().Trim() == "1")
                        iAir_Rating_Point++;

                    if (dr_1["minus_price"].ToString().Trim() == "1")
                        iAir_Rating_Point--;
                    if (dr_1["minus_trans"].ToString().Trim() == "1")
                        iAir_Rating_Point--;
                    if (dr_1["minus_response"].ToString().Trim() == "1")
                        iAir_Rating_Point--;
                    if (dr_1["minus_account"].ToString().Trim() == "1")
                        iAir_Rating_Point--;
                }
            }
            dr_1.Close();
            if (txt_Air_Basic_Point.Text!="")
                iAir_Rating_Total_Point = int.Parse(txt_Air_Basic_Point.Text) + iAir_Rating_Point;
            else
                iAir_Rating_Total_Point = iAir_Rating_Point;

            //===== 해상 운송 평가 재계산
            iSea_Rating_Point = 0;
            dr_1 = f_om_ptn_point_log.get_PTN_Point_Log(txt_PTN_Name.Text.Trim(), "S");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    if (dr_1["plus_price"].ToString().Trim() == "1")
                        iSea_Rating_Point++;
                    if (dr_1["plus_trans"].ToString().Trim() == "1")
                        iSea_Rating_Point++;
                    if (dr_1["plus_response"].ToString().Trim() == "1")
                        iSea_Rating_Point++;
                    if (dr_1["plus_account"].ToString().Trim() == "1")
                        iSea_Rating_Point++;

                    if (dr_1["minus_price"].ToString().Trim() == "1")
                        iSea_Rating_Point--;
                    if (dr_1["minus_trans"].ToString().Trim() == "1")
                        iSea_Rating_Point--;
                    if (dr_1["minus_response"].ToString().Trim() == "1")
                        iSea_Rating_Point--;
                    if (dr_1["minus_account"].ToString().Trim() == "1")
                        iSea_Rating_Point--;
                }
            }
            dr_1.Close();

            if (txt_Sea_Basic_Point.Text != "")
                iSea_Rating_Total_Point = int.Parse(txt_Sea_Basic_Point.Text) + iSea_Rating_Point;
            else
                iSea_Rating_Total_Point = iSea_Rating_Point;

            //===== 운송 평가 반영 완료
            sResult = f_om_ptn_main.update_PTN_Main(sPTN_Name, iAir_Rating_Total_Point.ToString(), iSea_Rating_Total_Point.ToString());

            //===== 운송 평가 자료 초기화
            chk_air_plus_price.Checked = false;
            chk_air_minus_price.Checked = false;
            chk_air_plus_trans.Checked = false;
            chk_air_minus_trans.Checked = false;
            chk_air_plus_response.Checked = false;
            chk_air_minus_response.Checked = false;
            chk_air_plus_account.Checked = false;
            chk_air_minus_account.Checked = false;

            chk_sea_plus_price.Checked = false;
            chk_sea_minus_price.Checked = false;
            chk_sea_plus_trans.Checked = false;
            chk_sea_minus_trans.Checked = false;
            chk_sea_plus_response.Checked = false;
            chk_sea_minus_response.Checked = false;
            chk_sea_plus_account.Checked = false;
            chk_sea_minus_account.Checked = false;

            memo_Data.Text = "";
          

            //=====
            cmd_Search_Click(null, null);

            //=====
            grd_List_View_Click(null, null);
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_PTN_Name.Text = "";
            txt_Air_Basic_Point.Text = "";
            txt_Sea_Basic_Point.Text = "";
            pop_Customer_ID.Text = "";
            txt_Customer_Name.Text = "";
            pop_Nation_ID.Text = "";
            txt_Nation_Name.Text = "";           
            chk_Not_Used.Checked = false;
            txt_Air_Point.Text = "";
            txt_Sea_Point.Text = "";      
            _tbl.Clear();
        }

                 

        
    }
}