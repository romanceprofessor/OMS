using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraEditors.Controls;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmSales_Input : DevExpress.XtraEditors.XtraForm
    {
        //=====
        public static string sDBO_Set = "";
        
        //===== Multi Window
        frmQuotation_Input _frmQuotation_Input = null;

        //=====
        DataTable dt_1 = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Per = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;
        
        public frmSales_Input()
        {
            InitializeComponent();

            txt_salesman.Items.Clear();
           if ((Common.comVarUserID == "SMS" || Common.comVarUserID == "DEV"))
            {
                txt_salesman.Items.Add("ALL");
                dr_1 = f_co_customer.get_SalesMan();
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        txt_salesman.Items.Add(dr_1["USER_ID"].ToString().Trim());
                    }

                }
            }
           else
           {

               panel_month.Visible = false;
               txt_salesman.Items.Add(Common.comVarUserID.Trim());
           }

         
            txt_salesman.SelectedIndex = 0;

            cmd_Search_Click(null, null);
        }


        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {
            //=====
           dt_1 = f_co_customer.get_Customer();        
                
           grd_Help1_View.Columns[0].FieldName = "cust_id";
           grd_Help1_View.Columns[1].FieldName = "cust_kname";
           grd_Help1.DataSource = dt_1;

           lbl_Title.Text = "[ CUSTOMER CODE ]";
           txt_DESC.Text = "";
           txt_DESC.Focus();
         
              //  dt_1 = f_om_sales.get_Sales_1(sDBO_Set);
              //  grd_Help1_View.Columns[0].FieldName = "cust_id";
              //  grd_Help1_View.Columns[1].FieldName = "cust_name";
              //  grd_Help1.DataSource = dt_1;
              //
              //  lbl_Title.Text = "[ TEMPORARY CUSTOMER CODE ]";
              //  txt_DESC.Text = "";
              //  txt_DESC.Focus();
           
        }

        private void txt_custid_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_customer.get_Customer();

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_user.Get_USER();
            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ SALES USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Item_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            dt_1 = f_co_item.get_Item();
            grd_Help1_View.Columns[0].FieldName = "item_id";
            grd_Help1_View.Columns[1].FieldName = "item_name";
            grd_Help1.DataSource = dt_1;

            lbl_Title.Text = "[ ITEM CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void frmSales_Input_Activated(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1260, 735);
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

      

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Cust_ID.Text == "")
            {
                txt_Cust_Name.Text = "";
                return;
            }

            dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                
            if (dt_1.Rows.Count > 0)
            {
                //=====
                txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Cust_ID.Text = "";
                txt_Cust_Name.Text = "";
            }
            dt_1.Dispose();
            
        }

      

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ TEMPORARY CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ SALES USER CODE ]": { search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }
                    case "[ ITEM CODE ]": { search_Code_Grid_View("ITEM_ID LIKE", "ITEM_NAME LIKE", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ CHANGE CUSTOMER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", txt_DESC.Text.Trim(), "THREE"); break; }

                    default: { break; }
                }
            }
        }

        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_Key, string sArg_Flag)
        {
            //=====
            switch (sArg_Flag)
            {
                case "TWO":
                    DataRow[] dr_Imsi_1 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " + sArg_SQL_Text_2 + " '%" + sArg_Key + "%'");

                    if (dr_Imsi_1.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_1.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    break;

                case "THREE":
                    DataRow[] dr_Imsi_2 = dt_1.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " + sArg_SQL_Text_2 + " '%" + sArg_Key + "%'" +
                                           " OR " + sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi_2.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi_2.CopyToDataTable();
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
                case "[ CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                case "[ TEMPORARY CUSTOMER CODE ]": { pop_Cust_ID.Text = sCode; break; }
                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Cust_ID.ClosePopup();

            //=====
            dt_1.Dispose();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sDate   = txt_date.Text.Trim().Replace("-", "");
            string sUserid = Common.comVarUserID;
            string sCustid = txt_custid.Text.Trim();

            if (txt_custid.Text == "")
            {
                XtraMessageBox.Show("고객 Cust ID 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_custid.Focus();
                return;
            }

            if (txt_date.Text == "")
            {
                XtraMessageBox.Show("날짜가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                txt_date.Focus();
                return;
            }

          
            //=====
            Cursor.Current = Cursors.WaitCursor;

            //===== Save
            dr_1 = f_om_sales.get_Sales(sDate, sUserid, sCustid);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                //===== Update
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                sResult = f_om_sales.get_SalesMeeting_UPDATE(sDate.Replace("-", ""), sUserid, sCustid, mom_Meet_Contents.Text.Trim().Replace("'", "''"));

            }
            else
            {
                //===== Save
                sResult = f_om_sales_meeting.save_Sales_Meeting(sCustid, sDate.Replace("-", ""), mom_Meet_Contents.Text.Trim().Replace("'", "''"), sUserid, "");
            }

            //=====
            cmd_Search_Click(null, null);
        }


        private void HighlightKeyword(RichTextBox richTextBox, string keyword)
        {
            int startIndex = 0;
            while ((startIndex = richTextBox.Text.IndexOf(keyword, startIndex, StringComparison.OrdinalIgnoreCase)) != -1)
            {
                richTextBox.Select(startIndex, keyword.Length); // 키워드 선택
                richTextBox.SelectionColor = Color.Red;         // 텍스트 색상 변경
                richTextBox.SelectionFont = new Font(richTextBox.Font, FontStyle.Bold); // 텍스트 굵게 처리
                startIndex += keyword.Length;                   // 다음 검색을 위해 위치 이동
            }
            richTextBox.Select(0, 0); // 선택 초기화
        }

        public void cmd_Search_Click(object sender, EventArgs e)
        {
        
            string sStartDate  = date_start.Text.Trim();
            string sEndDate    = date_end.Text.Trim();
            string sSalesMan   = txt_salesman.Text.Trim();
            string sTxtKeyword = txt_keyword.Text.Trim();


            formClear();
            Application.DoEvents();Cursor.Current = Cursors.WaitCursor;

            int sCnt = 0;
            dr_1 = f_om_sales.get_SalesMeeting_search(pop_Cust_ID.Text.Trim(), sStartDate, sEndDate, sSalesMan, sTxtKeyword);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    lst_M_Date.Items.Add(Common.convert_8_DateTime(dr_1["M_DATE"].ToString().Trim()) + " / " + dr_1["SALES_ID"].ToString().Trim() + " / " + dr_1["CUST_ID"].ToString().Trim());
                 

                    if (sCnt == 0)
                    {
                        txt_date.Text   = Common.convert_8_DateTime(dr_1["M_DATE"].ToString().Trim());
                        txt_userid.Text = dr_1["SALES_ID"].ToString().Trim();
                        txt_custid.Text = dr_1["CUST_ID"].ToString().Trim();

                        if (sTxtKeyword!="")
                        {
                            string contents = dr_1["M_CONTENTS"].ToString().Trim();
                            mom_Meet_Contents.Text = contents; // 기본 텍스트 설정

                            HighlightKeyword(mom_Meet_Contents, sTxtKeyword); // 키워드 강조
                            sCnt++;
                        }else{
                           mom_Meet_Contents.Text = dr_1["M_CONTENTS"].ToString().Trim();
                           sCnt++;
                        }
                      
                    }
                }

            }
            else
            {
                XtraMessageBox.Show("조회할 데이터가 없습니다...!   ", "[ Info ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;

                  
            }
            dr_1.Close();

          

            Cursor.Current = Cursors.Default;
        }

    

        private void formClear()
        {
            mom_Needs.Text         = ""; 
            mom_Meet_Contents.Text = "";
            mom_Needs.Text         = "";

            txt_date.Text   = "";
            txt_userid.Text = "";
            txt_custid.Text = "";
            lst_M_Date.Items.Clear();

        }

        public static string get_Process_Arrange_Repeat(string sArg_Sales_No, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result = "0";

            //=====
            SqlDataReader dr_3;

            //=====

            if (sArg_DBO_Set == "")
            {
                dr_3 = f_om_booking.get_Booking_SalesNo_Count(sArg_Sales_No, "");
            }
            else
            {
                dr_3 = f_om_booking.get_Booking_SalesNo_Count_Foreign(sArg_Sales_No, "", sArg_DBO_Set);
            }
            
            if (dr_3.HasRows)
            {
                dr_3.Read();

                sReturn_Result = dr_3["CNT"].ToString();
            }

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Search(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;

            //=====
            dr_3 = f_om_sales.get_Sales(sArg_Cust_ID, sArg_DBO_Set);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
                sReturn_Result = "NOT";

            dr_3.Close();

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Search_VNM(string sArg_Cust_ID)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;

            //=====
            dr_3 = f_om_sales.get_Sales_VNM(sArg_Cust_ID);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
                sReturn_Result = "NOT";

            dr_3.Close();

            //=====
            return sReturn_Result;
        }

        public static string get_Process_Contact(string sArg_Cust_ID, string sArg_DBO_Set)
        {
            //=====
            string sReturn_Result;

            //=====
            SqlDataReader dr_3;
            SqlDataReader dr_4;

            //=====
            dr_3 = f_om_sales_meeting.get_Sales_Meeting(sArg_Cust_ID, sArg_DBO_Set);
            if (dr_3.HasRows)
                sReturn_Result = "OK";
            else
            {
                //=====
                dr_4 = f_om_sales_ptn_detail.get_Sales_PTN_Detail(sArg_Cust_ID, sArg_DBO_Set);
                if (dr_4.HasRows)
                    sReturn_Result = "OK";
                else
                    sReturn_Result = "NOT";

                dr_4.Close();
            }
            dr_3.Close();

            //=====
            return sReturn_Result;
        }


        private void lst_M_Date_DoubleClick(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            txt_date.Text   = "";
            txt_userid.Text = "";
            txt_custid.Text = "";


            if (lst_M_Date.Text.Trim().Length > 0)
            {
                string[] splitResult = lst_M_Date.Text.Trim().Split('/');
                txt_date.Text   = splitResult[0];
                txt_userid.Text = splitResult[1];
                txt_custid.Text = splitResult[2];
                cmd_Sub_Search_Click(lst_M_Date.Text.Trim());
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Sub_Search_Click(string MdateSTR)
        {
            string[] splitResult = MdateSTR.Split('/');
            
            mom_Meet_Contents.Text = "";

            dr_1 = f_om_sales_meeting.get_Sales_Meeting2( splitResult[0].Trim().Replace("-", "").Replace("_", ""), splitResult[1].Trim(), splitResult[2].Trim() );
           if (dr_1.HasRows)
           {
               dr_1.Read();
               if(txt_keyword.Text.Trim() !=""){
                   string contents = dr_1["M_CONTENTS"].ToString().Trim();
                   mom_Meet_Contents.Text = contents; // 기본 텍스트 설정
                   HighlightKeyword(mom_Meet_Contents, txt_keyword.Text); // 키워드 강조
               }
               else
               {
                   mom_Meet_Contents.Text = dr_1["M_CONTENTS"].ToString().Trim();
               }
              
           }
           dr_1.Close();

           

            Application.DoEvents();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            
            if(txt_userid.Text.Trim() == Common.comVarUserID){

            }
            else if ((Common.comVarUserID == "SMS" || Common.comVarUserID == "DEV"))
            {

            }
            else
            {
                XtraMessageBox.Show("작성자만 삭제 가능합니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
           
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to Delete...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            string sDate   = txt_date.Text.Trim().Replace("-", "");
            string sUserid = txt_userid.Text.Trim();
            string sCustid = txt_custid.Text.Trim();

            string sResult = f_om_sales_meeting.delete_Sales_Meeting2(sDate, sUserid, sCustid );

            cmd_Search_Click(null, null);
            
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            if (pop_Cust_ID.Text.Trim() == "")
            {
                 XtraMessageBox.Show("고객 Cust ID 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                 txt_custid.Focus();
                 return;
            }

            new_custid.Text   = pop_Cust_ID.Text.Trim();
            new_custname.Text = txt_Cust_Name.Text.Trim();
            new_date.Text     = Common.convert_8_DateTime(Common.GetSystemDate());
            new_userid.Text   = Common.comVarUserID;
            new_meno.Text     = "";

            panel_new.Visible = true;
            panel_new.Anchor = AnchorStyles.None;

            int x = (this.ClientSize.Width - panel_new.Width) / 2;
            int y = (this.ClientSize.Height - panel_new.Height) / 2;

            panel_new.Location = new Point(x, y);

         
        }

  

        private void new_btnclose_Click(object sender, EventArgs e)
        {
            panel_new.Visible = false;
        }

        private void new_btnsave_Click(object sender, EventArgs e)
        {
            //=====
            string sResult = "";
            string sDate   = new_date.Text.Trim().Replace("-", "");
            string sUserid = Common.comVarUserID;
            string sCustid = new_custid.Text.Trim();

            if (sCustid == "")
            {
                XtraMessageBox.Show("고객 Cust ID 가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                new_custid.Focus();
                return;
            }

            if (sDate == "")
            {
                XtraMessageBox.Show("날짜가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                new_date.Focus();
                return;
            }


            //=====
            Cursor.Current = Cursors.WaitCursor;

            //===== Save
            dr_1 = f_om_sales.get_Sales(sDate, sUserid, sCustid);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                //===== Update
                dr_1.Close();

                DialogResult sYesNo = XtraMessageBox.Show("Would you like to up-date...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                    return;

                sResult = f_om_sales.get_SalesMeeting_UPDATE(sDate.Replace("-", ""), sUserid, sCustid, new_meno.Text.Trim().Replace("'", "''"));

            }
            else
            {
                //===== Save
                sResult = f_om_sales_meeting.save_Sales_Meeting(sCustid, sDate.Replace("-", ""), new_meno.Text.Trim().Replace("'", "''"), sUserid, "");
            }

            //=====
            cmd_Search_Click(null, null);
        }

   


 


       



    }
}