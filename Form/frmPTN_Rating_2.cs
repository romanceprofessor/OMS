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
    public partial class frmPTN_Rating_2 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();


        public frmPTN_Rating_2()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();           
        
        }

        private void CreateTable()
        {
            
            //=====           

            _tbl.Columns.Add("count_no", typeof(string));            
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("dest_code", typeof(string));
            _tbl.Columns.Add("dest_name", typeof(string));
            _tbl.Columns.Add("flogis_code", typeof(string));        
            _tbl.Columns.Add("point_price", typeof(string));
            _tbl.Columns.Add("point_trans", typeof(string));
            _tbl.Columns.Add("point_response", typeof(string));
            _tbl.Columns.Add("point_account", typeof(string));        
            _tbl.Columns.Add("not_used", typeof(string));
       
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

            string sNation_ID = "";
            string sNation_Name = "";           
            string sPartner_Name = "";
            string sDest_Code = "";
            string sDest_Name = "";
            int iCount_No = 0;          
            string sFlogis_Code, sNot_Used;
            string sPoint_Price = "", sPoint_Trans = "", sPoint_Response ="", sPoint_Account="";

            //=====
            Cursor.Current = Cursors.WaitCursor; 
            Application.DoEvents();

            grd_Ptn_List.DataSource = null;
            _tbl.Clear();

            SqlDataReader dr_1 = null;

            //=====
            DataRow[] dRow;

            DataTable dt_PTN_Main_Rating = null;

            dt_PTN_Main_Rating = f_om_ptn_mail_rating.get_PTN_Mail_Rating();

            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Partner_Name_Group_By("");
            iCount_No = 1;
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                 
                    sPartner_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();
                    sDest_Name = dr_1["DEST_NAME"].ToString().Trim();                                                                          
                    sNation_ID = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();                                      
                    sFlogis_Code = dr_1["FLOGIS_CODE"].ToString().Trim();
                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();

                    sPoint_Price ="";
                    sPoint_Trans = "";
                    sPoint_Response = "";
                    sPoint_Account = "";

                    //===== 파트너 평가 Table 에서 평가정보가 존재하는지 확인
                    dRow = dt_PTN_Main_Rating.Select("PTN_NAME = " + "'" + sPartner_Name + "' " + " AND " + "NATION_ID = " + "'" + sNation_ID + "' " + " AND " + "DEST_CODE = " + "'" + sDest_Code + "' ");
                    foreach (DataRow row in dRow)
                    {
                        sPoint_Price = row["POINT_PRICE"].ToString().Trim();
                        sPoint_Trans = row["POINT_TRANS"].ToString().Trim();
                        sPoint_Response = row["POINT_RESPONSE"].ToString().Trim();
                        sPoint_Account = row["POINT_ACCOUNT"].ToString().Trim();
                    }
                    Array.Clear(dRow, 0, dRow.Length);
                                                                       
                    //=====
                    main_Display_DataSet(iCount_No, sPartner_Name, sDest_Code, sDest_Name, sNation_ID, sNation_Name, sFlogis_Code, sPoint_Price, sPoint_Trans, sPoint_Response, sPoint_Account, sNot_Used);
                    iCount_No++;
                }
            }
            dr_1.Close();
            grd_Ptn_List.DataSource = _tbl;
            grd_Ptn_List_View.RefreshData();
            grd_Ptn_List.RefreshDataSource();

            if (txt_Row.Text != "")
            {
                grd_Ptn_List_View.FocusedRowHandle = int.Parse(txt_Row.Text);

                txt_Row.Text = "";
            }
            else
            {
                grd_Ptn_List_View.FocusedRowHandle = 0;
            }            

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }


        private void main_Display_DataSet(int sArg_Count_No, string sArg_Partner_Name, string sArg_Dest_Code, string sArg_Dest_Name, string sArg_Nation_ID, string sArg_Nation_Name,
                                          string sArg_Flogis_Code, string sArg_Point_Price, string sArg_Point_Trans, string sArg_Point_Response, string sArg_Point_Account, string sArg_Not_Used)
        {
            //=====
            DataRow dt_row = null;          
           

            //=====
            dt_row = _tbl.NewRow();
            dt_row["count_no"] = sArg_Count_No;
            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;          
            dt_row["ptn_name"] = sArg_Partner_Name;
            dt_row["dest_code"] = sArg_Dest_Code;
            if (sArg_Dest_Code != "")
                dt_row["dest_name"] = sArg_Dest_Code + "-" + sArg_Dest_Name;
            else
                dt_row["dest_name"] = "";
            dt_row["flogis_code"] = sArg_Flogis_Code;
            dt_row["point_price"] = sArg_Point_Price;
            dt_row["point_trans"] = sArg_Point_Trans;
            dt_row["point_response"] = sArg_Point_Response;
            dt_row["point_account"] = sArg_Point_Account;                      
            dt_row["not_used"] = sArg_Not_Used;
          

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
        }

        private void grd_Ptn_List_View_RowCellClick(object sender, DevExpress.XtraGrid.Views.Grid.RowCellClickEventArgs e)
        {
            //=====
            int iRowHandle;
            string sField_Name;

            txt_Row.Text = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====            
            iRowHandle = e.RowHandle;
            sField_Name = e.Column.FieldName;

            if (iRowHandle >= 0)
            {
                txt_PTN_Name.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                txt_Nation_ID.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString();
                txt_Nation_Name.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString();
                txt_Dest_Code.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                txt_Dest_Name.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "dest_name").ToString();               
                txt_Point_Price.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "point_price").ToString();
                txt_Point_Trans.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "point_trans").ToString();
                txt_Point_Response.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "point_response").ToString();
                txt_Point_Account.Text = grd_Ptn_List_View.GetRowCellValue(iRowHandle, "point_account").ToString();

                txt_Row.Text = iRowHandle.ToString();
            }            



            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            string sResult;
            SqlDataReader dr_1;

            if(txt_PTN_Name.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory [Partner Name]...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (txt_Nation_ID.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory [Nation Name]...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (txt_Dest_Code.Text.Trim() == "")
            {
                XtraMessageBox.Show("Please fill the blank for the mandatory [Dest Name]...!\0\0\0\0\0", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            DialogResult sYesrNo = XtraMessageBox.Show("Would you like to Rating it...?\0\0\0\0\0", "[ save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesrNo.ToString() == "Cancel")
            {
                Cursor.Current = Cursors.Default; Application.DoEvents();
                return;
            }

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
           
            dr_1 = f_om_ptn_mail_rating.get_PTN_Mail_Rating(txt_PTN_Name.Text.Trim(), txt_Nation_ID.Text.Trim(), txt_Dest_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                sResult = f_om_ptn_mail_rating.update_PTN_Mail_Rating(txt_PTN_Name.Text.Trim(), txt_Nation_ID.Text.Trim(), txt_Dest_Code.Text.Trim(), txt_Point_Price.Text.Trim(), txt_Point_Trans.Text.Trim(), txt_Point_Response.Text.Trim(), txt_Point_Account.Text.Trim());
            }
            else
            {
                sResult = f_om_ptn_mail_rating.save_PTN_Mail_Rating(txt_PTN_Name.Text.Trim(), txt_Nation_ID.Text.Trim(), txt_Dest_Code.Text.Trim(), txt_Point_Price.Text.Trim(), txt_Point_Trans.Text.Trim(), txt_Point_Response.Text.Trim(), txt_Point_Account.Text.Trim());
            }
            dr_1.Close();


            Cursor.Current = Cursors.Default; Application.DoEvents();

            cmd_Search_Click(null, null);

        }


        
    }
}