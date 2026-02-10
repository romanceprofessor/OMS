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
    public partial class frmPTN_Search : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Log = new DataTable();
       

        public frmPTN_Search()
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
            _tbl.Columns.Add("flogis_id", typeof(string));
            _tbl.Columns.Add("flogis_ename", typeof(string));
            _tbl.Columns.Add("port_id", typeof(string));
            _tbl.Columns.Add("port_name", typeof(string));          
            _tbl.Columns.Add("point", typeof(string));           
            _tbl.Columns.Add("not_used", typeof(string));
        }

        private void Log_CreateTable()
        {
            //=====
            _tbl_Log.Columns.Add("seq", typeof(string));
            _tbl_Log.Columns.Add("w_dt", typeof(string));
            _tbl_Log.Columns.Add("w_id", typeof(string));            
            _tbl_Log.Columns.Add("plus_price", typeof(string));
            _tbl_Log.Columns.Add("minus_price", typeof(string));
            _tbl_Log.Columns.Add("plus_trans", typeof(string));
            _tbl_Log.Columns.Add("minus_trans", typeof(string));
            _tbl_Log.Columns.Add("plus_response", typeof(string));
            _tbl_Log.Columns.Add("minus_response", typeof(string));
            _tbl_Log.Columns.Add("plus_account", typeof(string));
            _tbl_Log.Columns.Add("minus_account", typeof(string));
            _tbl_Log.Columns.Add("memo", typeof(string));
        }


      
      

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Clear_Click(object sender, EventArgs e)
        {
           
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
            string sNation_ID, sNation_Name, sPTN_Name, sPIC;
            string sFlogis_ID, sFlogis_Ename, sPoint, sNot_Used;
            string sAir_Basic_Point, sSea_Basic_Point, sPort_ID, sPort_Name;

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();
            _tbl.Clear();
            _tbl_Log.Clear();
            Application.DoEvents();
            grd_List.DataSource = null; 
            Application.DoEvents();
          
            //=====
            SqlDataReader dr_1 = null;

            if (rad_Partner.Checked == true)
                if (rad_Air.Checked == true)
                    dr_1 = f_om_ptn_main.get_PTN_Main_Partner_Search("A");
                else
                    dr_1 = f_om_ptn_main.get_PTN_Main_Partner_Search("S");
            else
            {
                if (rad_Air.Checked == true)
                    dr_1 = f_om_ptn_main.get_PTN_Main_Port_Search("A", pop_Airport_ID.Text.Trim());
                else
                    dr_1 = f_om_ptn_main.get_PTN_Main_Port_Search("S", pop_Seaport_ID.Text.Trim());
            }

            if (dr_1 == null) return;

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====                  
                    sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sFlogis_ID = dr_1["FLOGIS_ID"].ToString().Trim();
                    sFlogis_Ename = dr_1["FLOGIS_ENAME"].ToString().Trim();

                    if (rad_Air.Checked == true)
                    {
                        sPort_ID = dr_1["AIRPORT_ID"].ToString().Trim();
                        sPort_Name = dr_1["AIRPORT_NAME"].ToString().Trim();
                        sPoint = dr_1["AIR_POINT"].ToString().Trim();
                    }
                    else
                    {
                        sPort_ID = dr_1["SEAPORT_ID"].ToString().Trim();
                        sPort_Name = dr_1["SEAPORT_NAME"].ToString().Trim();
                        sPoint = dr_1["SEA_POINT"].ToString().Trim();        
                    }

                    
                              
                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sPTN_Name, sFlogis_ID, sFlogis_Ename, sPort_ID, sPort_Name, sPoint, sNot_Used);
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

        private void main_Display_DataSet(string sArg_PTN_Name, string sArg_Flogis_ID, string sArg_Flogis_Ename, string sArg_Port_ID, string sArg_Port_Name,
                                          string sArg_Point, string sArg_Not_Used)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();
          
            dt_row["ptn_name"] = sArg_PTN_Name;
            dt_row["flogis_id"] = sArg_Flogis_ID;
            dt_row["flogis_ename"] = sArg_Flogis_Ename;
            dt_row["port_id"] = sArg_Port_ID;
            dt_row["port_name"] = sArg_Port_Name;
            dt_row["point"] = sArg_Point;            
            if (sArg_Not_Used == "Y")
                dt_row["not_used"] = "사용중지";

            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
            rad_Partner.Checked = true;
            rad_Air.Checked = true;
            frmPTN_Rad_Partner_Checked();            
        }

        private void frmPTN_Rad_Partner_Checked()
        {           
            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
            pop_Airport_ID.Properties.ReadOnly = true;
            txt_Airport_Name.Properties.ReadOnly = true;
            pop_Seaport_ID.Properties.ReadOnly = true;
            txt_Seaport_Name.Properties.ReadOnly = true;
        }

        private void frmPTN_Rad_Port_Checked()
        {
            if (rad_Air.Checked == true)
            {
                pop_Airport_ID.Text = "";
                txt_Airport_Name.Text = "";
                pop_Seaport_ID.Text = "";
                txt_Seaport_Name.Text = "";
                pop_Airport_ID.Properties.ReadOnly = false;
                txt_Airport_Name.Properties.ReadOnly = false;
                pop_Seaport_ID.Properties.ReadOnly = true;
                txt_Seaport_Name.Properties.ReadOnly = true;
            }
            else
            {
                pop_Airport_ID.Text = "";
                txt_Airport_Name.Text = "";
                pop_Seaport_ID.Text = "";
                txt_Seaport_Name.Text = "";
                pop_Airport_ID.Properties.ReadOnly = true;
                txt_Airport_Name.Properties.ReadOnly = true;
                pop_Seaport_ID.Properties.ReadOnly = false;
                txt_Seaport_Name.Properties.ReadOnly = false;
            }
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sFlogis_ID = "", sFlogis_Name = "";
            string sPIC = "", sEmail = "", sSeq = "", sAir_Basic_Point = "", sSea_Basic_Point = "", sShip_Method = "";
            string sAirport_ID = "", sAirport_Name = "", sSeaport_ID = "", sSeaport_Name = "", sNot_used = "", sAir_Point = "", sSea_Point = "";
            string sW_DT, sW_ID, sPlus_Price, sMinus_Price, sPlus_Trans, sMinus_Trans, sPlus_Response, sMinus_Response, sPlus_Account, sMinus_Account, sMemo;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            cmd_Clear_Click(null, null);

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (rad_Air.Checked == true)
                sShip_Method = "A";
            else
                sShip_Method = "S";

            if (iRowHandle >= 0)
            {
                //=====                                              
                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString().Trim();

                //===== Email 가져오기
                _tbl_Log.Clear();
                Application.DoEvents();
                grd_List_Log.DataSource = null;
                Application.DoEvents();

                SqlDataReader dr_1 = null;
                int i = 1;
                dr_1 = f_om_ptn_point_log.get_PTN_Point_Log(sPTN_Name, sShip_Method);

                if (dr_1 == null) return;
                
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (i++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");
                        sW_DT =  Common.convert_8_DateTime(dr_1["w_dt"].ToString().Trim());
                        sW_ID = dr_1["w_id"].ToString().Trim();
                        sPlus_Price = dr_1["plus_price"].ToString().Trim();
                        sMinus_Price = dr_1["minus_price"].ToString().Trim();
                        sPlus_Trans = dr_1["plus_trans"].ToString().Trim();
                        sMinus_Trans = dr_1["minus_trans"].ToString().Trim();
                        sPlus_Response = dr_1["plus_response"].ToString().Trim();
                        sMinus_Response = dr_1["minus_response"].ToString().Trim();
                        sPlus_Account = dr_1["plus_account"].ToString().Trim();
                        sMinus_Account = dr_1["minus_account"].ToString().Trim();                       
                        sMemo = dr_1["memo"].ToString().Trim();

                        //=====
                        Log_Display_DataSet(sSeq, sW_DT, sW_ID, sPlus_Price, sMinus_Price, sPlus_Trans, sMinus_Trans, sPlus_Response, sMinus_Response, sPlus_Account, sMinus_Account, sMemo);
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

        private void Log_Display_DataSet(string sArg_SEQ, string sArg_W_DT, string sArg_W_ID, string sArg_Plus_Price, string sArg_Minus_Price, string sArg_Plus_Trans, string sArg_Minus_Trans,
                                         string sArg_Plus_Response, string sArg_Minus_Response, string sArg_Plus_Account, string sArg_Minus_Account, string sArg_Memo)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Log.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["w_dt"] = sArg_W_DT;
            dt_row["w_id"] = sArg_W_ID;

            dt_row["plus_price"] = sArg_Plus_Price;
            dt_row["minus_price"] = sArg_Minus_Price;
            dt_row["plus_trans"] = sArg_Plus_Trans;
            dt_row["minus_trans"] = sArg_Minus_Trans;
            dt_row["plus_response"] = sArg_Plus_Response;
            dt_row["minus_response"] = sArg_Minus_Response;
            dt_row["plus_account"] = sArg_Plus_Account;
            dt_row["minus_account"] = sArg_Minus_Account;
            dt_row["memo"] = sArg_Memo;
           
            _tbl_Log.Rows.Add(dt_row);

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
                case "[ AIR PORT CODE ]": { pop_Airport_ID.Text = sCode; break; }
                case "[ SEA PORT CODE ]": { pop_Seaport_ID.Text = sCode; break; }                    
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

        private void pop_Airport_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Airport_ID.Properties.PopupControl = pop_Help1;
            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
        }

        private void pop_Airport_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Airport_ID.Text.Trim() == "")
            {
                txt_Airport_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_air_port.get_AIR_Port_1(pop_Airport_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Airport_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Airport_ID.Text = "";
                txt_Airport_Name.Text = "";
            }
            dr_1.Close();

            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
        }

        private void pop_Airport_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ AIR PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
        }

        private void pop_Seaport_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Seaport_ID.Properties.PopupControl = pop_Help1;

            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
        }

        private void pop_Seaport_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Seaport_ID.Text.Trim() == "")
            {
                txt_Seaport_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_sea_port.get_SEA_Port_1(pop_Seaport_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Seaport_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Seaport_ID.Text = "";
                txt_Seaport_Name.Text = "";
            }
            dr_1.Close();

            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
        }

        private void pop_Seaport_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ SEA PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
        }

        private void rad_Partner_CheckedChanged(object sender, EventArgs e)
        {
            frmPTN_Rad_Partner_Checked();
        }

        private void rad_Port_CheckedChanged(object sender, EventArgs e)
        {
            frmPTN_Rad_Port_Checked();
        }

        private void rad_Air_CheckedChanged(object sender, EventArgs e)
        {
            pop_Seaport_ID.Properties.ReadOnly = true;
            txt_Seaport_Name.Properties.ReadOnly = true;
            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";

            pop_Airport_ID.Properties.ReadOnly = false;
            txt_Airport_Name.Properties.ReadOnly = false;
            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
        }

        private void rad_Sea_CheckedChanged(object sender, EventArgs e)
        {
            pop_Airport_ID.Properties.ReadOnly = true;
            txt_Airport_Name.Properties.ReadOnly = true;
            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";

            pop_Seaport_ID.Properties.ReadOnly = false;
            txt_Seaport_Name.Properties.ReadOnly = false;
            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
        }
      
        
    }
}