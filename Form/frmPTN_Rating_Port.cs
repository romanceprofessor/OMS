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
    public partial class frmPTN_Rating_Port : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();

        string sPort_ID_Cechk = "";
        string sPartner_Name_Cechk = "";

        public frmPTN_Rating_Port()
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
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("flogis_id", typeof(string));
            _tbl.Columns.Add("flogis_ename", typeof(string));
            _tbl.Columns.Add("point", typeof(string));          
            _tbl.Columns.Add("basic_point", typeof(string));
            _tbl.Columns.Add("port_id", typeof(string));
            _tbl.Columns.Add("port_name", typeof(string));
            _tbl.Columns.Add("not_used", typeof(string));
        }

        private void Log_CreateTable()
        {
            //=====
            _tbl_Log.Columns.Add("seq", typeof(string));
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
            _tbl_Log.Columns.Add("memo", typeof(string));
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
            string sFlogis_ID, sFlogis_Ename, sPoint, sNot_Used;
            string sBasic_Point, sPort_ID, sPort_Name, sShip_Method = "";
            int iFocus_Row = 0;

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();
            cmd_New_Click(null, null); 
            Application.DoEvents();
            grd_List.DataSource = null; Application.DoEvents();

            if (rad_Air.Checked == true)
                sShip_Method = "A";
            else
                sShip_Method = "S";

            //=====
            if (txt_PTN_Name.Text.Trim() != "" ) sSearch_Condition = "Partner Name";
                                 
            //=====
            SqlDataReader dr_1 = null;

            if (sSearch_Condition == "ALL") dr_1 = f_om_ptn_main.get_PTN_Port_Main(sShip_Method);
            if (sSearch_Condition == "Partner Name") dr_1 = f_om_ptn_main.get_PTN_Port_Main(sShip_Method, txt_PTN_Name.Text.Trim());
               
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
                    sPoint = dr_1["POINT"].ToString().Trim();                 
                    sBasic_Point = dr_1["BASIC_POINT"].ToString().Trim();

                    sPort_ID = dr_1["PORT_ID"].ToString().Trim();
                    sPort_Name = dr_1["PORT_NAME"].ToString().Trim();                  

                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sFlogis_ID, sFlogis_Ename, sPoint, sBasic_Point, sPort_ID, sPort_Name, sNot_Used);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();


            if (sPort_ID_Cechk != "")
            {
                for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
                {
                    if (grd_List_View.GetRowCellValue(i, "port_id").ToString().Trim() == sPort_ID_Cechk && grd_List_View.GetRowCellValue(i, "ptn_name").ToString().Trim() == sPartner_Name_Cechk)
                        iFocus_Row = i;
                }
                sPort_ID_Cechk = "";
                sPartner_Name_Cechk = "";
                grd_List_View.FocusedRowHandle = iFocus_Row;
            }
            else
            {
                grd_List_View.FocusedRowHandle = 0;
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_Flogis_ID, string sArg_Flogis_Ename,
                                          string sArg_Point, string sArg_Basic_Point, string sArg_Port_ID, string sArg_Port_Name, string sArg_Not_Used)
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
            dt_row["point"] = sArg_Point;           
            dt_row["basic_point"] = sArg_Basic_Point;
            dt_row["port_id"] = sArg_Port_ID;
            dt_row["port_name"] = sArg_Port_Name;
            if (sArg_Not_Used == "Y")
                dt_row["not_used"] = "사용중지";

            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
            rad_Air.Checked = true;
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sFlogis_ID = "", sFlogis_Name = "";
            string sSeq = "", sBasic_Point = "", sShip_Method = "";
            string sNot_used = "", sPoint = "", sPort_ID = "", sPort_Name = "";        

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();

            cmd_Clear_Click(null, null);

            if (rad_Air.Checked == true)
                sShip_Method = "A";
            else
                sShip_Method = "S";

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
                sBasic_Point = grd_List_View.GetRowCellValue(iRowHandle, "basic_point").ToString();        
                sPoint = grd_List_View.GetRowCellValue(iRowHandle, "point").ToString();
                sPort_ID = grd_List_View.GetRowCellValue(iRowHandle, "port_id").ToString().Trim();
                sPort_Name = grd_List_View.GetRowCellValue(iRowHandle, "port_name").ToString();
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
                txt_Basic_Point.Text = sBasic_Point;    
                txt_Point.Text = sPoint;
                txt_Port_ID.Text = sPort_ID;
                txt_Port_Name.Text = sPort_Name;

                //===== Log Data 가져오기
                SqlDataReader dr_1 = null;

                //Common.grid_Clear(grd_List_Log, _tbl_Log);
                grd_List_Log.DataSource = null;
                _tbl_Log.Clear();
                
                int i = 1;
                dr_1 = f_om_ptn_point_log.get_PTN_Port_Point_Log(sPTN_Name, sShip_Method, sPort_ID);               

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        DataRow dt_row = null;
                        dt_row = _tbl_Log.NewRow();                   

                        sSeq = (i++).ToString();           
                        dt_row["seq"] = Int32.Parse(sSeq).ToString("00");
                        dt_row["w_dt"] = Common.convert_8_DateTime(dr_1["w_dt"].ToString());
                        dt_row["w_id"] = dr_1["w_id"].ToString();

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
            string sPTN_Name = "", sShip_Method = "";
            string sChk_plus_price = "", sChk_minus_price = "", sChk_plus_trans="", sChk_minus_trans="", sChk_plus_response="", sChk_minus_response="", sChk_plus_account="", sChk_minus_account="";
            string sPort_ID = "", sPort_Name = "";
            int iAir_Rating_Point = 0, iAir_Rating_Total_Point = 0;
            int iSea_Rating_Point = 0, iSea_Rating_Total_Point = 0;

            //=====
            SqlDataReader dr_1 = null;

            DialogResult sYesNo = XtraMessageBox.Show("운송 평가를 반영하시겠습니까...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //===== 운송 평가 후 돌아올 위치 기억
            sPort_ID_Cechk = txt_Port_ID.Text;
            sPartner_Name_Cechk = txt_PTN_Name.Text.Trim();

            //=====
            if (rad_Air.Checked == true)
                sShip_Method = "A";
            else
                sShip_Method = "S";

            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();            

            //===== 평가
            if(chk_plus_price.Checked == true)
                sChk_plus_price = "1";
            if(chk_minus_price.Checked == true)
                sChk_minus_price = "1";
            if(chk_plus_trans.Checked == true)
                sChk_plus_trans = "1";
            if(chk_minus_trans.Checked == true)
                sChk_minus_trans = "1";
            if(chk_plus_response.Checked == true)
                sChk_plus_response = "1";
            if(chk_minus_response.Checked == true)
                sChk_minus_response = "1";
            if(chk_plus_account.Checked == true)
                sChk_plus_account = "1";
            if(chk_minus_account.Checked == true)
                sChk_minus_account = "1";

            sPort_ID = txt_Port_ID.Text.Trim();
            sPort_Name = txt_Port_Name.Text.Trim();

            //=====
            if (sChk_plus_price == "1" || sChk_minus_price == "1" || sChk_plus_trans == "1" || sChk_minus_trans == "1" ||
                sChk_plus_response == "1" || sChk_minus_response == "1" || sChk_plus_account == "1" || sChk_minus_account == "1")
            {
                sResult = f_om_ptn_point_log.save_PTN_Port_Point_Log(sPTN_Name, sShip_Method, sChk_plus_price, sChk_minus_price, sChk_plus_trans, sChk_minus_trans,
                                                                sChk_plus_response, sChk_minus_response, sChk_plus_account, sChk_minus_account, sPort_ID, sPort_Name, memo_Data.Text);
            }

            if (rad_Air.Checked == true)
            {
                //===== 항공 운송 평가 재계산
                iAir_Rating_Point = 0;
                dr_1 = f_om_ptn_point_log.get_PTN_Port_Point_Log(txt_PTN_Name.Text.Trim(), "A", sPort_ID);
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

                if (txt_Basic_Point.Text != "")
                    iAir_Rating_Total_Point = int.Parse(txt_Basic_Point.Text) + iAir_Rating_Point;
                else
                    iAir_Rating_Total_Point = iAir_Rating_Point;

                //===== 운송 평가 반영 완료
                sResult = f_om_ptn_airport.update_PTN_Port_Point(sPTN_Name, iAir_Rating_Total_Point.ToString(), sPort_ID);
            }
            else
            {
                //===== 해상 운송 평가 재계산
                iSea_Rating_Point = 0;
                dr_1 = f_om_ptn_point_log.get_PTN_Port_Point_Log(txt_PTN_Name.Text.Trim(), "S", sPort_ID);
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

                if (txt_Basic_Point.Text != "")
                    iSea_Rating_Total_Point = int.Parse(txt_Basic_Point.Text) + iSea_Rating_Point;
                else
                    iSea_Rating_Total_Point = iSea_Rating_Point;

                //===== 운송 평가 반영 완료
                sResult = f_om_ptn_seaport.update_PTN_Port_Point(sPTN_Name, iSea_Rating_Total_Point.ToString(), sPort_ID);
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

            txt_Port_ID.Text = "";
            txt_Port_Name.Text = "";

            memo_Data.Text = "";
          

            //=====
            cmd_Search_Click(null, null);

            //=====
            grd_List_View_Click(null, null);
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_PTN_Name.Text = "";
            txt_Basic_Point.Text = "";           
            pop_Customer_ID.Text = "";
            txt_Customer_Name.Text = "";
            pop_Nation_ID.Text = "";
            txt_Nation_Name.Text = "";           
            chk_Not_Used.Checked = false;
            txt_Point.Text = "";
            txt_Port_ID.Text = "";
            txt_Port_Name.Text = "";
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

                 

        
    }
}