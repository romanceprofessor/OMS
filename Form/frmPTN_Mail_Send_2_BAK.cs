using System;
using System.Data;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Diagnostics;

using DevExpress.XtraEditors;
using DevExpress.XtraGrid.Views.Grid;

using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.Form;
using OMS.SQL;
using F_LOGIS_CODE.CommonA;
using System.Runtime.InteropServices;
using System.IO;
using System.Text;
using System.Net.Mail;
using System.Drawing;

namespace OMS.Form
{
    public partial class frmPTN_Mail_Send_2_BAK : DevExpress.XtraEditors.XtraForm
    {
        //=====
        Point PanelMouseDownLocation;       

        //=====
        DataTable _tbl_SEA_Rate = new DataTable();
        DataTable _tbl_AIR_Rate = new DataTable();
        DataTable _tbl_SEA_Rate_2 = new DataTable();
        DataTable _tbl_AIR_Rate_2 = new DataTable();
        DataTable _tbl_PTN = new DataTable();
        DataTable dt_POPUP = new DataTable();
        
        //===== Log
        DataTable _tbl_Mail_Log = new DataTable();

        //===== Group Mail
        DataTable _tbl_Group_Mail = new DataTable();
        DataTable _tbl_Group_Mail_Address = new DataTable();

        //===== Mail Form
        DataTable _tbl_Mail_Form = new DataTable();
        DataTable _tbl_Mail_Form_Save = new DataTable();

        //=====
        string[] OrderFieldName = null;
        string[] OrderFieldName_AIR_Rate = null;

        public frmPTN_Mail_Send_2_BAK()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            grd_List_SEA_Rate.DataSource = CreateTable_SEA_Rate();
            grd_List_AIR_Rate.DataSource = CreateTable_AIR_Rate();

            grd_List_SEA_Rate_2.DataSource = CreateTable_SEA_Rate_2();
            grd_List_AIR_Rate_2.DataSource = CreateTable_AIR_Rate_2();

            CreateTable_PTN();
            CreateTable_Mail_Log();
            CreateTable_Group_Mail();
            CreateTable_Group_Mail_Address();
            CreateTable_Mail_Form();
            CreateTable_Mail_Form_Save();

            //===== 필드 Order 초기화
            OrderFieldName = new string[7];

            OrderFieldName[0] = "frt_name";
            OrderFieldName[1] = "20ft";
            OrderFieldName[2] = "40ft";
            OrderFieldName[3] = "40hq";
            OrderFieldName[4] = "sur_charge";
            OrderFieldName[5] = "free_time";
            OrderFieldName[6] = "validity";

            OrderFieldName_AIR_Rate = new string[12];
            OrderFieldName_AIR_Rate[0] = "frt_name";
            OrderFieldName_AIR_Rate[1] = "min";
            OrderFieldName_AIR_Rate[2] = "n";
            OrderFieldName_AIR_Rate[3] = "45";
            OrderFieldName_AIR_Rate[4] = "100";
            OrderFieldName_AIR_Rate[5] = "300";
            OrderFieldName_AIR_Rate[6] = "500";
            OrderFieldName_AIR_Rate[7] = "1000";
            OrderFieldName_AIR_Rate[8] = "fsc";
            OrderFieldName_AIR_Rate[9] = "other";
            OrderFieldName_AIR_Rate[10] = "routing";
            OrderFieldName_AIR_Rate[11] = "validity";
        }

        private DataTable CreateTable_SEA_Rate()
        {
            //=====
            _tbl_SEA_Rate.Columns.Add("frt_name", typeof(string));
            _tbl_SEA_Rate.Columns.Add("20ft", typeof(string));
            _tbl_SEA_Rate.Columns.Add("40ft", typeof(string));
            _tbl_SEA_Rate.Columns.Add("40hq", typeof(string));
            _tbl_SEA_Rate.Columns.Add("sur_charge", typeof(string));
            _tbl_SEA_Rate.Columns.Add("free_time", typeof(string));
            _tbl_SEA_Rate.Columns.Add("validity", typeof(string));

            return _tbl_SEA_Rate;
        }

        private DataTable CreateTable_SEA_Rate_2()
        {
            //=====
            _tbl_SEA_Rate_2.Columns.Add("frt_name", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("20ft", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("40ft", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("40hq", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("sur_charge", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("free_time", typeof(string));
            _tbl_SEA_Rate_2.Columns.Add("validity", typeof(string));

            return _tbl_SEA_Rate_2;
        }

        private DataTable CreateTable_AIR_Rate()
        {
            //=====
            _tbl_AIR_Rate.Columns.Add("frt_name", typeof(string));
            _tbl_AIR_Rate.Columns.Add("min", typeof(string));
            _tbl_AIR_Rate.Columns.Add("n", typeof(string));
            _tbl_AIR_Rate.Columns.Add("45", typeof(string));
            _tbl_AIR_Rate.Columns.Add("100", typeof(string));
            _tbl_AIR_Rate.Columns.Add("300", typeof(string));
            _tbl_AIR_Rate.Columns.Add("500", typeof(string));
            _tbl_AIR_Rate.Columns.Add("1000", typeof(string));
            _tbl_AIR_Rate.Columns.Add("fsc", typeof(string));
            _tbl_AIR_Rate.Columns.Add("other", typeof(string));
            _tbl_AIR_Rate.Columns.Add("routing", typeof(string));
            _tbl_AIR_Rate.Columns.Add("validity", typeof(string));

            return _tbl_AIR_Rate;
        }

        private DataTable CreateTable_AIR_Rate_2()
        {
            //=====
            _tbl_AIR_Rate_2.Columns.Add("frt_name", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("min", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("n", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("45", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("100", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("300", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("500", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("1000", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("fsc", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("other", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("routing", typeof(string));
            _tbl_AIR_Rate_2.Columns.Add("validity", typeof(string));

            return _tbl_AIR_Rate_2;
        }

        private void CreateTable_PTN()
        {
            //=====
            _tbl_PTN.Columns.Add("select", typeof(bool));
            _tbl_PTN.Columns.Add("nation_id", typeof(string));
            _tbl_PTN.Columns.Add("nation_name", typeof(string));
            _tbl_PTN.Columns.Add("ptn_name", typeof(string));
            _tbl_PTN.Columns.Add("dest_code", typeof(string));
            _tbl_PTN.Columns.Add("pic", typeof(string));
            _tbl_PTN.Columns.Add("email", typeof(string));

            _tbl_PTN.Columns.Add("check_wca", typeof(string));
            _tbl_PTN.Columns.Add("check_wpa", typeof(string));
            _tbl_PTN.Columns.Add("check_cqr", typeof(string));
            _tbl_PTN.Columns.Add("check_pfi", typeof(string));
            _tbl_PTN.Columns.Add("check_aa", typeof(string));
            _tbl_PTN.Columns.Add("check_ppl", typeof(string));
            _tbl_PTN.Columns.Add("check_cln", typeof(string));
            _tbl_PTN.Columns.Add("check_jcnet", typeof(string));
            _tbl_PTN.Columns.Add("check_none", typeof(string));

            _tbl_PTN.Columns.Add("point_price", typeof(string));
            _tbl_PTN.Columns.Add("point_trans", typeof(string));
            _tbl_PTN.Columns.Add("point_response", typeof(string));
            _tbl_PTN.Columns.Add("point_account", typeof(string));      

            _tbl_PTN.Columns.Add("not_used", typeof(string));
            _tbl_PTN.Columns.Add("not_send", typeof(string));
        }

        private void CreateTable_Group_Mail()
        {
            //=====
            _tbl_Group_Mail.Columns.Add("select", typeof(bool));
            _tbl_Group_Mail.Columns.Add("w_id", typeof(string));
            _tbl_Group_Mail.Columns.Add("group_mail_id", typeof(string));
            _tbl_Group_Mail.Columns.Add("group_mail_name", typeof(string));          
        }

        private void CreateTable_Group_Mail_Address()
        {
            //=====
            _tbl_Group_Mail_Address.Columns.Add("seq", typeof(string));
            _tbl_Group_Mail_Address.Columns.Add("ptn_name", typeof(string));
            _tbl_Group_Mail_Address.Columns.Add("pic", typeof(string));
            _tbl_Group_Mail_Address.Columns.Add("email", typeof(string));           
        }

        private void CreateTable_Mail_Form()
        {
            //=====
            _tbl_Mail_Form.Columns.Add("seq", typeof(string));
            _tbl_Mail_Form.Columns.Add("mail_memo", typeof(string));
            _tbl_Mail_Form.Columns.Add("mail_seq", typeof(string));
            _tbl_Mail_Form.Columns.Add("w_id", typeof(string));           

        }

        private void CreateTable_Mail_Form_Save()
        {
            //=====
            _tbl_Mail_Form_Save.Columns.Add("seq", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("mail_memo", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("mail_seq", typeof(string));
            _tbl_Mail_Form_Save.Columns.Add("w_id", typeof(string));

        }

        private void CreateTable_Mail_Log()
        {
            //=====
            _tbl_Mail_Log.Columns.Add("count_no", typeof(int));
            _tbl_Mail_Log.Columns.Add("send_dt", typeof(string));
            _tbl_Mail_Log.Columns.Add("send_id", typeof(string));
            _tbl_Mail_Log.Columns.Add("send_name", typeof(string));
            _tbl_Mail_Log.Columns.Add("send_email", typeof(string));
            _tbl_Mail_Log.Columns.Add("receiver_email", typeof(string));
            _tbl_Mail_Log.Columns.Add("subject", typeof(string));
            _tbl_Mail_Log.Columns.Add("air_pol", typeof(string));
            _tbl_Mail_Log.Columns.Add("air_pod", typeof(string));
            _tbl_Mail_Log.Columns.Add("sea_pol", typeof(string));
            _tbl_Mail_Log.Columns.Add("sea_pod", typeof(string));

            _tbl_Mail_Log.Columns.Add("send_no", typeof(string));
            _tbl_Mail_Log.Columns.Add("ptn_name", typeof(string));
            _tbl_Mail_Log.Columns.Add("dest_code", typeof(string));
            _tbl_Mail_Log.Columns.Add("rating", typeof(string));
            _tbl_Mail_Log.Columns.Add("contents", typeof(Image));
            _tbl_Mail_Log.Columns.Add("logsend_no", typeof(string));
            
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void frmPTN_Mail_Send_Load(object sender, EventArgs e)
        {
            //=====
            tab_Main.SelectedTabPage = tab_Rate;

            //===== 초기값 발송자 이메일 주소 설정
            txt_MailFrom.Text = Common.comVarUserEMail;

            //===== 초기값 발송자 영문 이름 설정
            txt_EngName.Text = Common.comVarUser_E_Name;                

            //===== Outlook 서명 가져오기
            ReadSignatureCombo();

            //===== log 파일 조회 날짜 설정
            dtm_Date1.Text = DateTime.Today.AddDays(-7).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Today.AddDays(+2).ToString("yyyy-MM-dd");

            //===== 조회 리스트 표시
            //cmd_Search_Click(null, null);

        }

        private void cmd_Row_Del_SEA_Rate_Click(object sender, EventArgs e)
        {
            //=====
            if (grd_List_SEA_Rate_View.FocusedRowHandle > -1)
                grd_List_SEA_Rate_View.DeleteRow(grd_List_SEA_Rate_View.FocusedRowHandle);
        }

        private void cmd_Row_Add_SEA_Rate_Click(object sender, EventArgs e)
        {
            //=====
            DataRow row = _tbl_SEA_Rate.NewRow();
            int iPos = grd_List_SEA_Rate_View.GetDataSourceRowIndex(grd_List_SEA_Rate_View.FocusedRowHandle) + 1;

            if (iPos >= 0)
            {
                _tbl_SEA_Rate.Rows.InsertAt(row, iPos);
                _tbl_SEA_Rate.AcceptChanges();
            }
            else
            {
                grd_List_SEA_Rate_View.AddNewRow();
                grd_List_SEA_Rate_View.RefreshData();
            }
        }

        private void Grid_Cell_Up_SEA_Rate()
        {
            //=====
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_List_SEA_Rate_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index <= 0) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index - 1);

            for (int i = 0; i < 7; i++)
            {
                object val1 = row1[OrderFieldName[i]];
                object val2 = row2[OrderFieldName[i]];
                row1[OrderFieldName[i]] = val2;
                row2[OrderFieldName[i]] = val1;
            }

            view.FocusedRowHandle = index - 1;
        }

        private void Grid_Cell_Down_SEA_Rate()
        {
            //=====
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_List_SEA_Rate_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index >= view.DataRowCount - 1) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index + 1);

            for (int i = 0; i < 7; i++)
            {
                object val1 = row1[OrderFieldName[i]];
                object val2 = row2[OrderFieldName[i]];
                row1[OrderFieldName[i]] = val2;
                row2[OrderFieldName[i]] = val1;
            }

            view.FocusedRowHandle = index + 1;
        }

        private void Grid_Cell_Up_AIR_Rate()
        {
            //=====
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_List_AIR_Rate_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index <= 0) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index - 1);

            for (int i = 0; i < 12; i++)
            {
                object val1 = row1[OrderFieldName_AIR_Rate[i]];
                object val2 = row2[OrderFieldName_AIR_Rate[i]];
                row1[OrderFieldName_AIR_Rate[i]] = val2;
                row2[OrderFieldName_AIR_Rate[i]] = val1;
            }

            view.FocusedRowHandle = index - 1;
        }

        private void Grid_Cell_Down_AIR_Rate()
        {
            //=====
            DevExpress.XtraGrid.Views.Grid.GridView view = grd_List_AIR_Rate_View;
            view.GridControl.Focus();
            int index = view.FocusedRowHandle;
            if (index >= view.DataRowCount - 1) return;

            DataRow row1 = view.GetDataRow(index);
            DataRow row2 = view.GetDataRow(index + 1);

            for (int i = 0; i < 12; i++)
            {
                object val1 = row1[OrderFieldName_AIR_Rate[i]];
                object val2 = row2[OrderFieldName_AIR_Rate[i]];
                row1[OrderFieldName_AIR_Rate[i]] = val2;
                row2[OrderFieldName_AIR_Rate[i]] = val1;
            }

            view.FocusedRowHandle = index + 1;
        }

        private void cmd_Row_Up_SEA_Rate_Click(object sender, EventArgs e)
        {
            //=====
            Grid_Cell_Up_SEA_Rate();
        }

        private void cmd_Row_Down_SEA_Rate_Click(object sender, EventArgs e)
        {
            //=====
            Grid_Cell_Down_SEA_Rate();
        }

        private void cmd_Row_Add_AIR_Rate_Click(object sender, EventArgs e)
        {
            //=====
            DataRow row = _tbl_AIR_Rate.NewRow();
            int iPos = grd_List_AIR_Rate_View.GetDataSourceRowIndex(grd_List_AIR_Rate_View.FocusedRowHandle) + 1;

            if (iPos >= 0)
            {
                _tbl_AIR_Rate.Rows.InsertAt(row, iPos);
                _tbl_AIR_Rate.AcceptChanges();
            }
            else
            {
                grd_List_AIR_Rate_View.AddNewRow();
                grd_List_AIR_Rate_View.RefreshData();
            }
        }

        private void cmd_Row_Del_AIR_Rate_Click(object sender, EventArgs e)
        {
            //=====
            if (grd_List_AIR_Rate_View.FocusedRowHandle > -1)
                grd_List_AIR_Rate_View.DeleteRow(grd_List_AIR_Rate_View.FocusedRowHandle);
        }

        private void cmd_Row_Up_AIR_Rate_Click(object sender, EventArgs e)
        {
            //=====
            Grid_Cell_Up_AIR_Rate();
        }

        private void cmd_Row_Down_AIR_Rate_Click(object sender, EventArgs e)
        {
            //=====
            Grid_Cell_Down_AIR_Rate();
        }

        private void cmd_Loss_Rate_ALL_Apply_Click(object sender, EventArgs e)
        {
            //=====
            string sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sDest_Code; 
            string sW_ID, sGroup_Mail_ID, sGroup_Mail_Name;
            string sPoint_Price = "", sPoint_Trans = "", sPoint_Response = "", sPoint_Account = "";

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_PTN.Clear(); 
            Application.DoEvents();
            grd_List_Select.DataSource = null; 
            Application.DoEvents();
            chk_ALL.Checked = false;

            //=====
            SqlDataReader dr_1 = null;

            //=====
            DataRow[] dRow;

            DataTable dt_PTN_Main_Rating = null;

            dt_PTN_Main_Rating = f_om_ptn_mail_rating.get_PTN_Mail_Rating();

            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(pop_Nation_ID.Text, pop_Nation_ID2.Text, pop_Nation_ID3.Text, pop_Nation_ID4.Text, "");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sNation_ID = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
                    sPTN_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sPIC = dr_1["PIC"].ToString().Trim();
                    sEMail = dr_1["EMAIL"].ToString().Trim();
                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();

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

                    sPoint_Price = "";
                    sPoint_Trans = "";
                    sPoint_Response = "";
                    sPoint_Account = "";

                    //===== 파트너 평가 Table 에서 평가정보가 존재하는지 확인
                    dRow = dt_PTN_Main_Rating.Select("PTN_NAME = " + "'" + sPTN_Name + "' " + " AND " + "NATION_ID = " + "'" + sNation_ID + "' " + " AND " + "DEST_CODE = " + "'" + sDest_Code + "' ");
                    foreach (DataRow row in dRow)
                    {
                        sPoint_Price = row["POINT_PRICE"].ToString().Trim();
                        sPoint_Trans = row["POINT_TRANS"].ToString().Trim();
                        sPoint_Response = row["POINT_RESPONSE"].ToString().Trim();
                        sPoint_Account = row["POINT_ACCOUNT"].ToString().Trim();
                    }
                    Array.Clear(dRow, 0, dRow.Length);

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sDest_Code, sPIC, sEMail, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sPoint_Price, sPoint_Trans, sPoint_Response, sPoint_Account);
                }
            }
            dr_1.Close();
            grd_List_Select.DataSource = _tbl_PTN;
            grd_List_Select_View.RefreshData();
            grd_List_Select.RefreshDataSource();
            grd_List_Select_View.FocusedRowHandle = 0;

            //===== Group Mail 가져오기
            _tbl_Group_Mail.Clear(); 
            Application.DoEvents(); 
            grd_List_Group.DataSource = null;
            Application.DoEvents();
            
            dr_1 = f_om_ptn_mail_group.get_PTN_Mail_Group_Body();         
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sW_ID = dr_1["W_ID"].ToString().Trim();
                    sGroup_Mail_ID = dr_1["GROUP_MAIL_ID"].ToString().Trim();
                    sGroup_Mail_Name = dr_1["GROUP_MAIL_NAME"].ToString().Trim();                           

                    //=====
                    Group_Mail_Display_DataSet(sW_ID, sGroup_Mail_ID, sGroup_Mail_Name);
                }
            }
            dr_1.Close();
            grd_List_Group.DataSource = _tbl_Group_Mail;
            grd_List_Group_View.RefreshData();
            grd_List_Group.RefreshDataSource();
            grd_List_Group_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_Dest_Code, string sArg_PIC, string sArg_EMail,
                                          string sArg_WCA, string sArg_WPA, string sArg_CQR, string sArg_PFI, string sArg_AA, string sArg_PPL, string sArg_CLN, string sArg_JCNET, string sArg_None,
                                          string sArg_Not_Used, string sArg_Not_Send, string sArg_Point_Price, string sArg_Point_Trans, string sArg_Point_Response, string sArg_Point_Account)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_PTN.NewRow();
            dt_row["select"] = false;
            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;
            dt_row["ptn_name"] = sArg_PTN_Name;
            dt_row["dest_code"] = sArg_Dest_Code;
            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_EMail;

            dt_row["check_wca"] = sArg_WCA;
            dt_row["check_wpa"] = sArg_WPA;
            dt_row["check_cqr"] = sArg_CQR;
            dt_row["check_pfi"] = sArg_PFI;
            dt_row["check_aa"] = sArg_AA;
            dt_row["check_ppl"] = sArg_PPL;
            dt_row["check_cln"] = sArg_CLN;
            dt_row["check_jcnet"] = sArg_JCNET;
            dt_row["check_none"] = sArg_None;

            dt_row["point_price"] = sArg_Point_Price;
            dt_row["point_trans"] = sArg_Point_Trans;
            dt_row["point_response"] = sArg_Point_Response;
            dt_row["point_account"] = sArg_Point_Account;                   

            dt_row["not_used"] = sArg_Not_Used;
            dt_row["not_send"] = sArg_Not_Send;

            _tbl_PTN.Rows.Add(dt_row);
        }

        private void Group_Mail_Display_DataSet(string sArg_W_ID, string sArg_Group_Mail_ID, string sArg_Group_Mail_Name)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Group_Mail.NewRow();
            dt_row["select"] = false;
            dt_row["w_id"] = sArg_W_ID;
            dt_row["group_mail_id"] = sArg_Group_Mail_ID;
            dt_row["group_mail_name"] = sArg_Group_Mail_Name;                       

            _tbl_Group_Mail.Rows.Add(dt_row);
        }

        private void cmd_Mail_Text_Search_Click(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject.Text = ""; mem_Body.Text = ""; mem_End.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_body.get_Mail_Body("");
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject.Text = dr_1["SUBJECT"].ToString().Trim();
                mem_Body.Text = dr_1["G_BODY"].ToString().Trim();
                mem_End.Text = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Mail_Text_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            sResult = f_om_mail_body.delete_PTN_Mail_Body();

            //=====
            sResult = f_om_mail_body.save_Mail_Body(txt_Subject.Text.Trim(), mem_Body.Text.Trim(), mem_End.Text.Trim());

            //=====
            cmd_Mail_Text_Search_Click(null, null);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Mail_Preview_Click(object sender, EventArgs e)
        {
            string sOutlook_Body = "";
            string sfrt_name = "", s20ft= "", s40ft= "", s40hq= "", ssur_charge= "", sfree_time= "", svalidity= "";
            string sAfrt_name = "", sAmin = "", sAn = "", sA45 = "", sA100 = "", sA300 = "", sA500 = "", sA1000 = "", sAfsc = "", sAother = "", sArouting = "", sAvalidity = "";
            bool bCheck = false;
            
            int iMailAddressCount = 0;
            string sPartnerName = "";
            string sPIC = "";
            string sMailAddress = "";
            string sGroup_Mail_ID = "";
            
            //=====
            SqlDataReader dr_1;
                  
            //===== 아웃룩 실행중 : 1,3         실행중이 아님 : 0,2  ===== 오피스 버전에 따라 다름
            if (Process.GetProcessesByName("OUTLOOK").Count().Equals(0) || Process.GetProcessesByName("OUTLOOK").Count().Equals(2))
            {
                Process.Start("outlook.exe");

                XtraMessageBox.Show("Outlook Start....  ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            //===== 메일 그룹 선택 여부 체크           
            for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {
                    sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
                    dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sGroup_Mail_ID, "");
                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                            sPartnerName = dr_1["ptn_name"].ToString().Trim() +"\n";
                            sPIC = dr_1["pic"].ToString().Trim() +"\n";
                            sMailAddress = dr_1["email"].ToString().Trim() +"\n";

                            iMailAddressCount++;
                        }
                    }
                    dr_1.Close();
                }
            }


            
            //===== 단일 메일 선택 여부 체크
            for (int i = 0; i < grd_List_Select_View.DataRowCount; i++)
            {
                bCheck = (bool)grd_List_Select_View.GetRowCellValue(i, "select");
                if (bCheck == true)
                {
                    sPartnerName = grd_List_Select_View.GetRowCellValue(i, "ptn_name") + "\n";
                    sPIC = grd_List_Select_View.GetRowCellValue(i, "pic") + "\n";
                    sMailAddress = grd_List_Select_View.GetRowCellValue(i, "email") + "\n";
                    iMailAddressCount++;
                }
            }

            if (iMailAddressCount == 0)
            {
                XtraMessageBox.Show("No email address selected... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            Microsoft.Office.Interop.Outlook.Application outApp = null;

            outApp = Marshal.GetActiveObject("Outlook.Application") as Microsoft.Office.Interop.Outlook.Application;
            Microsoft.Office.Interop.Outlook.MailItem mailItem = (Microsoft.Office.Interop.Outlook.MailItem)outApp.CreateItem((Microsoft.Office.Interop.Outlook.OlItemType.olMailItem));


            mailItem.To = sMailAddress;

            //==== 메일 제목
            mailItem.Subject = txt_Subject.Text;
                     
            //===== 메일 내용
            sOutlook_Body = "<font size=2 face=Tahoma>";

            //===== 인사말

            sOutlook_Body = sOutlook_Body + " Email Address : " + sMailAddress + " 외 " + (iMailAddressCount-1).ToString() + "명 [ 실제 메일 발송 내역에는 표시 안됨 ]<br/>" ;

            if (sPIC.Trim() != "")
            {
                sOutlook_Body = sOutlook_Body + " Dear " + sPIC + "<br/><br/>";
            }
                
            sOutlook_Body = sOutlook_Body + mem_Body.Text.Replace("\n", "<br/>");
                        

            if (chk_Sea_Data.Checked == true)
            {

                //===== Ocean Information Start ==============================================================================================================
                sOutlook_Body = sOutlook_Body +
                "<br/><br/>[ Ocean Information ]<br/><br>" +
                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>POL</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_SEA_POL_Name.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>POD</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_SEA_POD_Name.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>Comodity</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_SEA_Item.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                "</table>" +
                "<br/>" +
                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                     "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>O/F</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>20FT</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>40FT</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>40HQ</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Surcharges</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Free Time</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Validity</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>";

                for (int i = 0; i <= grd_List_SEA_Rate_View.DataRowCount - 1; i++)
                {

                    sfrt_name = grd_List_SEA_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                    s20ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "20ft").ToString().Trim();
                    s40ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "40ft").ToString().Trim();
                    s40hq = grd_List_SEA_Rate_View.GetRowCellValue(i, "40hq").ToString().Trim();
                    ssur_charge = grd_List_SEA_Rate_View.GetRowCellValue(i, "sur_charge").ToString().Trim();
                    sfree_time = grd_List_SEA_Rate_View.GetRowCellValue(i, "free_time").ToString().Trim();
                    svalidity = grd_List_SEA_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                    sOutlook_Body = sOutlook_Body +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + sfrt_name + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + s20ft + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + s40ft + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + s40hq + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + ssur_charge + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sfree_time + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + svalidity + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>";
                }


                sOutlook_Body = sOutlook_Body +
                "</table><br/>";

                if (mem_SEA_Remark.Text.Trim() != "")
                {
                    sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                    "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                      "<tr valign=top style='height:24.95pt;'>" +
                        "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left; text-valign:top'>" +
                                "<font size=2 face=Tahoma>" + mem_SEA_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                            "</p>" +
                        "</td>" +
                      "</tr>" +
                    "</table><br/>";
                }
                //===== Ocean Information End ==============================================================================================================

            }

            if (chk_Air_Data.Checked == true)
            {

                //===== Air Information Start ==============================================================================================================
                sOutlook_Body = sOutlook_Body +
                "<br/><br/>[ Air Information ]<br/><br>" +
                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>AOL</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_AIR_POL_Name.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>AOD</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_AIR_POD_Name.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>Comodity</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + txt_AIR_Item.Text + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>" +
                "</table>" +
                "<br/>" +
                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                     "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>A/F</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>MIN</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>N</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>45</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>100</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>300</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>500</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>1000</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>FSC</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Others</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Routing</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:center'>" +
                                "<font size=2 face=Tahoma>Validity</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>";

                for (int i = 0; i <= grd_List_AIR_Rate_View.DataRowCount - 1; i++)
                {

                    sAfrt_name = grd_List_AIR_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                    sAmin = grd_List_AIR_Rate_View.GetRowCellValue(i, "min").ToString().Trim();
                    sAn = grd_List_AIR_Rate_View.GetRowCellValue(i, "n").ToString().Trim();
                    sA45 = grd_List_AIR_Rate_View.GetRowCellValue(i, "45").ToString().Trim();
                    sA100 = grd_List_AIR_Rate_View.GetRowCellValue(i, "100").ToString().Trim();
                    sA300 = grd_List_AIR_Rate_View.GetRowCellValue(i, "300").ToString().Trim();
                    sA500 = grd_List_AIR_Rate_View.GetRowCellValue(i, "500").ToString().Trim();
                    sA1000 = grd_List_AIR_Rate_View.GetRowCellValue(i, "1000").ToString().Trim();
                    sAfsc = grd_List_AIR_Rate_View.GetRowCellValue(i, "fsc").ToString().Trim();
                    sAother = grd_List_AIR_Rate_View.GetRowCellValue(i, "other").ToString().Trim();
                    sArouting = grd_List_AIR_Rate_View.GetRowCellValue(i, "routing").ToString().Trim();
                    sAvalidity = grd_List_AIR_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                    sOutlook_Body = sOutlook_Body +
                    "<tr style='height:24.95pt'>" +
                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + sAfrt_name + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sAmin + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sAn + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sA45 + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sA100 + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sA300 + "</font>" +
                            "</p>" +
                        "</td>" +

                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sA500 + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sA1000 + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sAfsc + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sAother + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:right'>" +
                                "<font size=2 face=Tahoma>" + sArouting + "</font>" +
                            "</p>" +
                        "</td>" +
                        "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left'>" +
                                "<font size=2 face=Tahoma>" + sAvalidity + "</font>" +
                            "</p>" +
                        "</td>" +
                    "</tr>";
                }


                sOutlook_Body = sOutlook_Body +
                "</table><br/>";

                if (mem_AIR_Remark.Text.Trim() != "")
                {
                    sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                    "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                      "<tr valign=top style='height:24.95pt;'>" +
                        "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                            "<p align=center style='text-align:left; text-valign:top'>" +
                                "<font size=2 face=Tahoma>" + mem_AIR_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                            "</p>" +
                        "</td>" +
                      "</tr>" +
                    "</table><br/>";
                }
                //===== Air Information End ==============================================================================================================
            }

            //===== Body과 맺음말 사이 띄우기
            sOutlook_Body = sOutlook_Body + "<br/><br/>";

            //===== 맺음말
            sOutlook_Body = sOutlook_Body + mem_End.Text.Replace("\n", "<br/>");

            sOutlook_Body = sOutlook_Body + "<br/><br/>";

            sOutlook_Body = sOutlook_Body + "</font>";

            if (chk_Signature.Checked == true)
            {
                if (cbo_Signature.Text == "")
                {
                    MessageBox.Show("서명이 선택되지 않았습니다.");
                }
                else
                {
                    mailItem.HTMLBody = sOutlook_Body + ReadSignature(cbo_Signature.Text); //===== 아웃룩 서명 추가
                }
            }
            else
            {
                mailItem.HTMLBody = sOutlook_Body;
            }                       

            mailItem.Importance = Microsoft.Office.Interop.Outlook.OlImportance.olImportanceHigh;            
            mailItem.Display(true);

            Application.DoEvents();

        }

        //===== 아웃룩 서명 가져오기
        private void ReadSignatureCombo()
        {
            string appDataDir = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\\Microsoft\\Signatures";
            string signature = string.Empty;            
            string sWindowsID = "";           
           
            DirectoryInfo diInfo = new DirectoryInfo(appDataDir);

            if (diInfo.Exists)
            {
                FileInfo[] fiSignature = diInfo.GetFiles("*.htm");              
                //===== 서명 이름 찾기
                if (fiSignature.Length > 0)
                {
                    for (int i = 0; i < fiSignature.Length; i++)
                    {
                        sWindowsID = fiSignature[i].Name.Replace(".htm", "");
                        cbo_Signature.Properties.Items.Add(sWindowsID.ToString().Trim());
                    }
                    cbo_Signature.Text = fiSignature[0].Name.Replace(".htm", "");

                }
                else
                {
                    chk_Signature.Checked = false;
                }
            }
            
        }

        private string ReadSignature(string Arg_ID)
        {
            string appDataDir = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\\Microsoft\\Signatures";
            string signature = string.Empty;
            string sWindowsID = "";
            int iSelectSignature = 0;

            DirectoryInfo diInfo = new DirectoryInfo(appDataDir);

            if (diInfo.Exists)
            {
                FileInfo[] fiSignature = diInfo.GetFiles("*.htm");

                //===== 선택된 ID 찾기
                for (int i = 0; i < fiSignature.Length; i++)
                {
                    sWindowsID = fiSignature[i].Name.Replace(".htm", "");
                    if (Arg_ID == sWindowsID)
                        iSelectSignature = i;                    
                }
                               
                //===== 서명 이름 찾기
                //sWindowsID = fiSignature[0].Name.Replace(".htm", "");


                if (fiSignature.Length > 0)
                {
                    StreamReader sr = new StreamReader(fiSignature[iSelectSignature].FullName, Encoding.Default);
                    signature = sr.ReadToEnd();

                    if (!string.IsNullOrEmpty(signature))
                    {
                        string fileName = fiSignature[iSelectSignature].Name.Replace(fiSignature[iSelectSignature].Extension, string.Empty);
                        signature = signature.Replace(fileName + "_files/", appDataDir + "/" + fileName + "_files/").Replace("src=\"" + Arg_ID + ".files/image001.gif\"", "src=\"http://fmols.co.kr/images/FormanMembership.gif\"");
                    }
                }
            }
            return signature;
        }       

        private void display_Mail_Form_Pannel()
        {            
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form.Clear(); Application.DoEvents();
            grd_List_Mail_Form.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            if(chk_All_Data.Checked == true)
                dr_1 = f_om_mail_body.get_Mail_Body_All("");
            else
                dr_1 = f_om_mail_body.get_Mail_Body("");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form.DataSource = _tbl_Mail_Form;
            grd_List_Mail_Form_View.RefreshData();
            grd_List_Mail_Form.RefreshDataSource();
            grd_List_Mail_Form_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();


            pnl_Mail_Form_Search.Location = new Point(440, 131);
            pnl_Mail_Form_Search.Visible = true;
        }

        private void Mail_Form_Display_DataSet(string sArg_SEQ, string sMail_Memo, string sMail_Seq, string sArg_W_ID)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Form.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["mail_memo"] = sMail_Memo;
            dt_row["mail_seq"] = sMail_Seq;
            dt_row["w_id"] = sArg_W_ID;
           
            _tbl_Mail_Form.Rows.Add(dt_row);
        }


        private void display_Body_Message(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject.Text = ""; mem_Body.Text = ""; mem_End.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_body.get_Mail_Body_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject.Text = dr_1["SUBJECT"].ToString().Trim();
                mem_Body.Text = dr_1["G_BODY"].ToString().Trim();
                mem_End.Text = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void display_Body_Message_Log(string sArg_Send_No)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            txt_Subject_2.Text = ""; mem_Body_2.Text = ""; mem_End_2.Text = "";

            Application.DoEvents();

            //=====
            SqlDataReader dr_1 = f_om_mail_sendlog_body.get_Mail_Body_Mail_Seq(sArg_Send_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                txt_Subject_2.Text = dr_1["SUBJECT"].ToString().Trim();
                mem_Body_2.Text = dr_1["G_BODY"].ToString().Trim();
                mem_End_2.Text = dr_1["BODY_END"].ToString().Trim();
            }
            dr_1.Close();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }


        private void display_SEA_Rate(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            string sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;

            //=====
            SqlDataReader dr_1 = f_om_mail_rate_sea_main.get_Mail_Rate_SEA_Main_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                pop_SEA_POL_Code.Text = dr_1["POL_CODE"].ToString().Trim();
                pop_SEA_POD_Code.Text = dr_1["POD_CODE"].ToString().Trim();

                txt_SEA_POL_Name.Text = dr_1["POL"].ToString().Trim();
                txt_SEA_POD_Name.Text = dr_1["POD"].ToString().Trim();
                txt_SEA_Item.Text = dr_1["ITEM"].ToString().Trim();
                mem_SEA_Remark.Text = dr_1["REMARK"].ToString().Trim();

                //=====
                SqlDataReader dr_2 = f_om_mail_rate_sea_sub.get_Mail_Rate_SEA_Sub_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        sSeq = dr_2["SEQ"].ToString().Trim();
                        sFRT_Name = dr_2["FRT_NAME"].ToString().Trim();
                        sC_20 = dr_2["C_20"].ToString().Trim();
                        sC_40 = dr_2["C_40"].ToString().Trim();
                        sC_40hq = dr_2["C_40HQ"].ToString().Trim();
                        sSur_charge = dr_2["SUR_CHARGE"].ToString().Trim();
                        sFree_Time = dr_2["FREE_TIME"].ToString().Trim();
                        sValidity = dr_2["VALIDITY"].ToString().Trim();

                        //=====
                        display_SEA_DataSet(sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity);
                    }
                }
                dr_2.Close();
            }
            dr_1.Close();
            grd_List_SEA_Rate.DataSource = _tbl_SEA_Rate;
            grd_List_SEA_Rate_View.RefreshData();
            grd_List_SEA_Rate.RefreshDataSource();
            grd_List_SEA_Rate_View.FocusedRowHandle = 0;
        }

        private void display_SEA_Rate_Log(string sArg_Send_No)
        {
            //=====
            string sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;

            //=====
            SqlDataReader dr_1 = f_om_mail_sendlog_rate_sea_main.get_Mail_Rate_SEA_Main_Mail_Seq(sArg_Send_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();

                pop_SEA_POL_Code_2.Text = dr_1["POL_CODE"].ToString().Trim();
                pop_SEA_POD_Code_2.Text = dr_1["POD_CODE"].ToString().Trim();

                txt_SEA_POL_Name_2.Text = dr_1["POL"].ToString().Trim();
                txt_SEA_POD_Name_2.Text = dr_1["POD"].ToString().Trim();
                txt_SEA_Item_2.Text = dr_1["ITEM"].ToString().Trim();
                mem_SEA_Remark_2.Text = dr_1["REMARK"].ToString().Trim();

                //=====
                SqlDataReader dr_2 = f_om_mail_sendlog_rate_sea_sub.get_Mail_Rate_SEA_Sub_Mail_Seq(sArg_Send_No);
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        sSeq = dr_2["SEQ"].ToString().Trim();
                        sFRT_Name = dr_2["FRT_NAME"].ToString().Trim();
                        sC_20 = dr_2["C_20"].ToString().Trim();
                        sC_40 = dr_2["C_40"].ToString().Trim();
                        sC_40hq = dr_2["C_40HQ"].ToString().Trim();
                        sSur_charge = dr_2["SUR_CHARGE"].ToString().Trim();
                        sFree_Time = dr_2["FREE_TIME"].ToString().Trim();
                        sValidity = dr_2["VALIDITY"].ToString().Trim();

                        //=====
                        display_SEA_DataSet_2(sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity);
                    }
                }
                dr_2.Close();
            }
            dr_1.Close();
            grd_List_SEA_Rate_2.DataSource = _tbl_SEA_Rate_2;
            grd_List_SEA_Rate_2_View.RefreshData();
            grd_List_SEA_Rate_2.RefreshDataSource();
            grd_List_SEA_Rate_2_View.FocusedRowHandle = 0;
        }

        private void display_SEA_DataSet_2(string sArg_FRT_Name, string sArg_C20, string sArg_C40, string sArg_C40HQ, string sArg_Sur_Charge, string sArg_Free_Time, string sArg_Validity)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_SEA_Rate_2.NewRow();

            dt_row["frt_name"] = sArg_FRT_Name;
            dt_row["20ft"] = sArg_C20;
            dt_row["40ft"] = sArg_C40;
            dt_row["40hq"] = sArg_C40HQ;
            dt_row["sur_charge"] = sArg_Sur_Charge;
            dt_row["free_time"] = sArg_Free_Time;
            dt_row["validity"] = sArg_Validity;

            _tbl_SEA_Rate_2.Rows.Add(dt_row);
        }

        private void display_AIR_Rate(string sArg_Mail_Seq, string sArg_W_ID)
        {
            //=====
            string sSeq, sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity;

            //=====
            SqlDataReader dr_1 = f_om_mail_rate_air_main.get_Mail_Rate_AIR_Main_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                pop_AIR_POL_Code.Text = dr_1["POL_CODE"].ToString().Trim();
                pop_AIR_POD_Code.Text = dr_1["POD_CODE"].ToString().Trim();

                txt_AIR_POL_Name.Text = dr_1["POL"].ToString().Trim();
                txt_AIR_POD_Name.Text = dr_1["POD"].ToString().Trim();
                txt_AIR_Item.Text = dr_1["ITEM"].ToString().Trim();
                mem_AIR_Remark.Text = dr_1["REMARK"].ToString().Trim();

                //=====
                SqlDataReader dr_2 = f_om_mail_rate_air_sub.get_Mail_Rate_AIR_Sub_Mail_Seq(sArg_Mail_Seq, sArg_W_ID);
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        sSeq = dr_2["SEQ"].ToString().Trim();
                        sFRT_Name = dr_2["FRT_NAME"].ToString().Trim();
                        sMIN = dr_2["MIN"].ToString().Trim();
                        sN = dr_2["N"].ToString().Trim();
                        s45 = dr_2["F_45"].ToString().Trim();
                        s100 = dr_2["F_100"].ToString().Trim();
                        s300 = dr_2["F_300"].ToString().Trim();
                        s500 = dr_2["F_500"].ToString().Trim();
                        s1000 = dr_2["F_1000"].ToString().Trim();
                        sFSC = dr_2["FSC"].ToString().Trim();
                        sOther = dr_2["OTHER"].ToString().Trim();
                        sRouting = dr_2["ROUTING"].ToString().Trim();
                        sValidity = dr_2["VALIDITY"].ToString().Trim();

                        //=====
                        display_AIR_DataSet(sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity);
                    }
                }
                dr_2.Close();
            }
            dr_1.Close();
            grd_List_AIR_Rate.DataSource = _tbl_AIR_Rate;
            grd_List_AIR_Rate_View.RefreshData();
            grd_List_AIR_Rate.RefreshDataSource();
            grd_List_AIR_Rate_View.FocusedRowHandle = 0;
        }

        private void display_AIR_Rate_Log(string sArg_Send_No)
        {
            //=====
            string sSeq, sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity;

            //=====
            SqlDataReader dr_1 = f_om_mail_sendlog_rate_air_main.get_Mail_Rate_AIR_Main_Mail_Seq(sArg_Send_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                pop_AIR_POL_Code_2.Text = dr_1["POL_CODE"].ToString().Trim();
                pop_AIR_POD_Code_2.Text = dr_1["POD_CODE"].ToString().Trim();

                txt_AIR_POL_Name_2.Text = dr_1["POL"].ToString().Trim();
                txt_AIR_POD_Name_2.Text = dr_1["POD"].ToString().Trim();
                txt_AIR_Item_2.Text = dr_1["ITEM"].ToString().Trim();
                mem_AIR_Remark_2.Text = dr_1["REMARK"].ToString().Trim();

                //=====
                SqlDataReader dr_2 = f_om_mail_sendlog_rate_air_sub.get_Mail_Rate_AIR_Sub_Mail_Seq(sArg_Send_No);
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        sSeq = dr_2["SEQ"].ToString().Trim();
                        sFRT_Name = dr_2["FRT_NAME"].ToString().Trim();
                        sMIN = dr_2["MIN"].ToString().Trim();
                        sN = dr_2["N"].ToString().Trim();
                        s45 = dr_2["F_45"].ToString().Trim();
                        s100 = dr_2["F_100"].ToString().Trim();
                        s300 = dr_2["F_300"].ToString().Trim();
                        s500 = dr_2["F_500"].ToString().Trim();
                        s1000 = dr_2["F_1000"].ToString().Trim();
                        sFSC = dr_2["FSC"].ToString().Trim();
                        sOther = dr_2["OTHER"].ToString().Trim();
                        sRouting = dr_2["ROUTING"].ToString().Trim();
                        sValidity = dr_2["VALIDITY"].ToString().Trim();

                        //=====
                        display_AIR_DataSet_2(sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity);
                    }
                }
                dr_2.Close();
            }
            dr_1.Close();
            grd_List_AIR_Rate_2.DataSource = _tbl_AIR_Rate_2;
            grd_List_AIR_Rate_2_View.RefreshData();
            grd_List_AIR_Rate_2.RefreshDataSource();
            grd_List_AIR_Rate_2_View.FocusedRowHandle = 0;
        }

        private void display_AIR_DataSet_2(string sArg_FRT_Name, string sArg_MIN, string sArg_N, string sArg_45, string sArg_100, string sArg_300, string sArg_500, string sArg_1000,
                                         string sArg_FSC, string sArg_Other, string sArg_Routing, string sArg_Validity)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_AIR_Rate_2.NewRow();

            dt_row["frt_name"] = sArg_FRT_Name;
            dt_row["min"] = sArg_MIN;
            dt_row["n"] = sArg_N;
            dt_row["45"] = sArg_45;
            dt_row["100"] = sArg_100;
            dt_row["300"] = sArg_300;
            dt_row["500"] = sArg_500;
            dt_row["1000"] = sArg_1000;
            dt_row["fsc"] = sArg_FSC;
            dt_row["other"] = sArg_Other;
            dt_row["routing"] = sArg_Routing;
            dt_row["validity"] = sArg_Validity;

            _tbl_AIR_Rate_2.Rows.Add(dt_row);
        }

        private void display_AIR_DataSet(string sArg_FRT_Name, string sArg_MIN, string sArg_N, string sArg_45, string sArg_100, string sArg_300, string sArg_500, string sArg_1000, 
                                         string sArg_FSC, string sArg_Other, string sArg_Routing, string sArg_Validity)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_AIR_Rate.NewRow();

            dt_row["frt_name"] = sArg_FRT_Name;
            dt_row["min"] = sArg_MIN;
            dt_row["n"] = sArg_N;
            dt_row["45"] = sArg_45;
            dt_row["100"] = sArg_100;
            dt_row["300"] = sArg_300;
            dt_row["500"] = sArg_500;
            dt_row["1000"] = sArg_1000;
            dt_row["fsc"] = sArg_FSC;
            dt_row["other"] = sArg_Other;
            dt_row["routing"] = sArg_Routing;
            dt_row["validity"] = sArg_Validity;

            _tbl_AIR_Rate.Rows.Add(dt_row);
        }

        private void display_SEA_DataSet(string sArg_FRT_Name, string sArg_C20, string sArg_C40, string sArg_C40HQ, string sArg_Sur_Charge, string sArg_Free_Time, string sArg_Validity)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_SEA_Rate.NewRow();

            dt_row["frt_name"] = sArg_FRT_Name;
            dt_row["20ft"] = sArg_C20;
            dt_row["40ft"] = sArg_C40;
            dt_row["40hq"] = sArg_C40HQ;
            dt_row["sur_charge"] = sArg_Sur_Charge;
            dt_row["free_time"] = sArg_Free_Time;
            dt_row["validity"] = sArg_Validity;

            _tbl_SEA_Rate.Rows.Add(dt_row);
        }

        private void fun_Rate_Part_Clear()
        {
            //=====
            txt_SEA_POL_Name.Text = ""; txt_SEA_POD_Name.Text = ""; txt_SEA_Item.Text = "";
            _tbl_SEA_Rate.Clear(); grd_List_SEA_Rate.DataSource = null;
            mem_SEA_Remark.Text = "";

            txt_AIR_POL_Name.Text = ""; txt_AIR_POD_Name.Text = ""; txt_AIR_Item.Text = "";
            _tbl_AIR_Rate.Clear(); grd_List_AIR_Rate.DataSource = null;
            mem_AIR_Remark.Text = "";

            Application.DoEvents();
        }

        private void fun_Rate_Part_Log_Clear()
        {
            //=====
            txt_SEA_POL_Name_2.Text = ""; txt_SEA_POD_Name_2.Text = ""; txt_SEA_Item_2.Text = "";
            _tbl_SEA_Rate_2.Clear(); grd_List_SEA_Rate_2.DataSource = null;
            mem_SEA_Remark_2.Text = "";

            txt_AIR_POL_Name_2.Text = ""; txt_AIR_POD_Name_2.Text = ""; txt_AIR_Item_2.Text = "";
            _tbl_AIR_Rate_2.Clear(); grd_List_AIR_Rate_2.DataSource = null;
            mem_AIR_Remark_2.Text = "";

            Application.DoEvents();
        }
       
        private void cmd_Mail_Send_Click(object sender, EventArgs e)
        {
            string sOutlook_Body = "";
            string sfrt_name = "", s20ft = "", s40ft = "", s40hq = "", ssur_charge = "", sfree_time = "", svalidity = "";
            string sAfrt_name = "", sAmin = "", sAn = "", sA45 = "", sA100 = "", sA300 = "", sA500 = "", sA1000 = "", sAfsc = "", sAother = "", sArouting = "", sAvalidity = "";
            bool bCheck = false;

            int iMailAddressTotalCount = 0;
            int iMailAddressCount = 0;           

            string sPartnerName = "";
            string sPIC = "";
            string sMailAddress = "";
            string sMail_Send_Result = "";
            string sResult;
            string sGroup_Mail_ID;
            string sMailSend_SN, sNew_MailSend_SN;
            string sTemp_No;
            int iTemp_No;
            string sNot_Used = "N";
            string sNot_Send = "N";

            SqlDataReader dr_1 = null, dr_2 = null;

            lst_Log.Items.Clear();

            //===== 메일 수신자 선택 여부 체크
            for (int j = 0; j < grd_List_Select_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Select_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {                   
                    iMailAddressCount++;
                }
            }

            //===== 메일 그룹 선택 여부 체크
            for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {
                    sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
                    dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sGroup_Mail_ID, "");
                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                           
                            iMailAddressCount++;
                        }
                    }
                    dr_1.Close();
                }
            }

            if (txt_MailFrom.Text.Trim() == "")
            {
                XtraMessageBox.Show("EeMail Address is required ! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_MailFrom.Focus();

                return;
            }
            if (txt_EngName.Text.Trim() == "")
            {
                XtraMessageBox.Show("English Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txt_EngName.Focus();
                return;
            }

            if (iMailAddressCount == 0)
            {
                XtraMessageBox.Show("No email address selected... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            iMailAddressTotalCount = iMailAddressCount;
            txt_Total_Count.Text = "0/" + iMailAddressTotalCount.ToString();
           

            iMailAddressCount = 0;

            //===== 메일 전송 여부 확인
            DialogResult sYesNo = XtraMessageBox.Show("Do you want to send mail...?   ", "[ Send ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;        
    
            //======= Mail 전송 No 생성           
            sMailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd");
            dr_1 = f_om_mail_log.get_Mail_Log_SN(sMailSend_SN);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                //=====
                sTemp_No = dr_1["send_no"].ToString().Trim().Substring(dr_1["send_no"].ToString().Trim().Length - 3, 3);
                iTemp_No = int.Parse(sTemp_No) + 1;
                if (iTemp_No > 99)
                {
                    sTemp_No = iTemp_No.ToString();
                }
                else if (iTemp_No > 9)
                {
                    sTemp_No = "0" + iTemp_No.ToString();
                }
                else
                {
                    sTemp_No = "00" + iTemp_No.ToString();
                }

                sNew_MailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd") + sTemp_No;

            }
            else
            {
                sNew_MailSend_SN = "MSL" + DateTime.Today.ToString("yyyyMMdd") + "001";
            }
            dr_1.Close();


            lst_Log.Items.Add("..............................Mail Send Start.............................");
            lst_Log.Items.Add(" ");

            //====================================================================================================
            //====================================================================================================
            //===== 그룹 메일 발송 시작            
            //====================================================================================================
            //====================================================================================================
            for (int j = 0; j < grd_List_Group_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Group_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {
                    sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(j, "group_mail_id").ToString(); ;
                    dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sGroup_Mail_ID, "");
                    if (dr_1.HasRows)
                    {
                        while (dr_1.Read())
                        {
                            //=====                         
                            sPartnerName = dr_1["ptn_name"].ToString().Trim();
                            sPIC = dr_1["pic"].ToString().Trim();
                            sMailAddress = dr_1["email"].ToString().Trim();

                            //===== 메일 내용
                            sOutlook_Body = "<font size=2 face=Tahoma>";

                            //===== 인사말
                            if (sPIC.Trim() != "")
                            {
                                sOutlook_Body = sOutlook_Body + " Dear " + sPIC + "<br/><br/>";             //===== PIC
                            }
                            
                            sOutlook_Body = sOutlook_Body + mem_Body.Text.Replace("\n", "<br/>");
                                                       

                            if (chk_Sea_Data.Checked == true)
                            {

                                //===== Ocean Information Start ==============================================================================================================
                                sOutlook_Body = sOutlook_Body +
                                "<br/><br/>[ Ocean Information ]<br/><br>" +
                                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>POL</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_SEA_POL_Name.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>POD</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_SEA_POD_Name.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>Comodity</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_SEA_Item.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                "</table>" +
                                "<br/>" +
                                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                                     "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>O/F</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>20FT</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>40FT</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>40HQ</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Surcharges</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Free Time</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Validity</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>";

                                for (int i = 0; i <= grd_List_SEA_Rate_View.DataRowCount - 1; i++)
                                {

                                    sfrt_name = grd_List_SEA_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                                    s20ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "20ft").ToString().Trim();
                                    s40ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "40ft").ToString().Trim();
                                    s40hq = grd_List_SEA_Rate_View.GetRowCellValue(i, "40hq").ToString().Trim();
                                    ssur_charge = grd_List_SEA_Rate_View.GetRowCellValue(i, "sur_charge").ToString().Trim();
                                    sfree_time = grd_List_SEA_Rate_View.GetRowCellValue(i, "free_time").ToString().Trim();
                                    svalidity = grd_List_SEA_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                                    sOutlook_Body = sOutlook_Body +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + sfrt_name + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + s20ft + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + s40ft + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + s40hq + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + ssur_charge + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sfree_time + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + svalidity + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>";
                                }


                                sOutlook_Body = sOutlook_Body +
                                "</table><br/>";

                                if (mem_SEA_Remark.Text.Trim() != "")
                                {
                                    sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                                    "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                                      "<tr valign=top style='height:24.95pt;'>" +
                                        "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left; text-valign:top'>" +
                                                "<font size=2 face=Tahoma>" + mem_SEA_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                      "</tr>" +
                                    "</table><br/>";
                                }
                                //===== Ocean Information End ==============================================================================================================

                            }

                            if (chk_Air_Data.Checked == true)
                            {
                                //===== Air Information Start ==============================================================================================================
                                sOutlook_Body = sOutlook_Body +
                                "<br/><br/>[ Air Information ]<br/><br>" +
                                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>AOL</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_AIR_POL_Name.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>AOD</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_AIR_POD_Name.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>Comodity</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + txt_AIR_Item.Text + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>" +
                                "</table>" +
                                "<br/>" +
                                "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                                     "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>A/F</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>MIN</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>N</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>45</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>100</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>300</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>500</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>1000</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>FSC</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Others</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Routing</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:center'>" +
                                                "<font size=2 face=Tahoma>Validity</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>";

                                for (int i = 0; i <= grd_List_AIR_Rate_View.DataRowCount - 1; i++)
                                {

                                    sAfrt_name = grd_List_AIR_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                                    sAmin = grd_List_AIR_Rate_View.GetRowCellValue(i, "min").ToString().Trim();
                                    sAn = grd_List_AIR_Rate_View.GetRowCellValue(i, "n").ToString().Trim();
                                    sA45 = grd_List_AIR_Rate_View.GetRowCellValue(i, "45").ToString().Trim();
                                    sA100 = grd_List_AIR_Rate_View.GetRowCellValue(i, "100").ToString().Trim();
                                    sA300 = grd_List_AIR_Rate_View.GetRowCellValue(i, "300").ToString().Trim();
                                    sA500 = grd_List_AIR_Rate_View.GetRowCellValue(i, "500").ToString().Trim();
                                    sA1000 = grd_List_AIR_Rate_View.GetRowCellValue(i, "1000").ToString().Trim();
                                    sAfsc = grd_List_AIR_Rate_View.GetRowCellValue(i, "fsc").ToString().Trim();
                                    sAother = grd_List_AIR_Rate_View.GetRowCellValue(i, "other").ToString().Trim();
                                    sArouting = grd_List_AIR_Rate_View.GetRowCellValue(i, "routing").ToString().Trim();
                                    sAvalidity = grd_List_AIR_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                                    sOutlook_Body = sOutlook_Body +
                                    "<tr style='height:24.95pt'>" +
                                        "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + sAfrt_name + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sAmin + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sAn + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sA45 + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sA100 + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sA300 + "</font>" +
                                            "</p>" +
                                        "</td>" +

                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sA500 + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sA1000 + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sAfsc + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sAother + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:right'>" +
                                                "<font size=2 face=Tahoma>" + sArouting + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                        "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left'>" +
                                                "<font size=2 face=Tahoma>" + sAvalidity + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                    "</tr>";
                                }


                                sOutlook_Body = sOutlook_Body +
                                "</table><br/>";

                                if (mem_AIR_Remark.Text.Trim() != "")
                                {
                                    sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                                    "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                                      "<tr valign=top style='height:24.95pt;'>" +
                                        "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                                            "<p align=center style='text-align:left; text-valign:top'>" +
                                                "<font size=2 face=Tahoma>" + mem_AIR_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                                            "</p>" +
                                        "</td>" +
                                      "</tr>" +
                                    "</table><br/>";
                                }
                                //===== Air Information End ==============================================================================================================
                            }

                            //===== Body과 맺음말 사이 띄우기
                            sOutlook_Body = sOutlook_Body + "<br/><br/>";

                            //===== 맺음말
                            sOutlook_Body = sOutlook_Body + mem_End.Text.Replace("\n", "<br/><br/>");

                            sOutlook_Body = sOutlook_Body + "<br/><br/>";

                            sOutlook_Body = sOutlook_Body + "</font>";

                            if (chk_Signature.Checked == true)
                            {
                                if (cbo_Signature.Text == "")
                                {
                                    MessageBox.Show("서명이 선택되지 않았습니다.");
                                }
                                else
                                {
                                    sOutlook_Body = sOutlook_Body + ReadSignature(cbo_Signature.Text); //===== 아웃룩 서명 추가
                                }
                            }

                            //===== 메일 검사 (사용 중지 / 발송 금지 체크)
                            sNot_Used = "N";
                            sNot_Send = "N";
                            dr_2 = f_om_ptn_mail_body.get_PTN_Mail_Body_1(sMailAddress,"");
                            if (dr_2.HasRows)
                            {
                                dr_2.Read();
                                //=====
                                if (dr_2["not_used"].ToString().Trim() == "Y")
                                    sNot_Used = "Y";
                                if (dr_2["not_send"].ToString().Trim() == "Y")
                                    sNot_Send = "Y";

                            }
                            dr_2.Close();

                            //===== 메일 발송 시작
                            if (sNot_Used == "N" && sNot_Send == "N")
                                sMail_Send_Result = Mail_Send_PTN(txt_MailFrom.Text, txt_EngName.Text, sMailAddress, sOutlook_Body, txt_Subject.Text, txt_Attach_File.Text);
                            else
                                sMail_Send_Result = "Error";

                            if (sMail_Send_Result == "OK")
                            {
                                lst_Log.Items.Add(sMailAddress + " : OK");
                            }
                            else
                            {
                                if (sNot_Used == "Y")
                                    lst_Log.Items.Add(sMailAddress + " : 사용 중지 업체");
                                else if (sNot_Send == "Y")
                                    lst_Log.Items.Add(sMailAddress + " : Auto Mail 발송 금지");
                                else
                                    lst_Log.Items.Add(sMailAddress + " : Error");
                            }

                            //===== 발송 메일 수량
                            iMailAddressCount++;

                            txt_Total_Count.Text = iMailAddressCount.ToString() + "/" + iMailAddressTotalCount.ToString();

                            //===== 정상 메일인 경우에만 로그 저장
                            if (sMail_Send_Result == "OK")
                            {
                                string sSea_POL = "", sSea_POD = "", sAir_POL = "", sAir_POD = "";
                                string sAir_POL_Code = "", sAir_POD_Code = "", sSea_POL_Code = "", sSea_POD_Code = "";
                                //===== 메일 로그 저장                    
                                if (chk_Air_Data.Checked == true)
                                {
                                    sAir_POL_Code = pop_AIR_POL_Code.Text.Trim();
                                    sAir_POD_Code = pop_AIR_POD_Code.Text.Trim();
                                    sAir_POL = txt_AIR_POL_Name.Text.Trim();
                                    sAir_POD = txt_AIR_POD_Name.Text.Trim();
                                }

                                if (chk_Sea_Data.Checked == true)
                                {
                                    sSea_POL_Code = pop_SEA_POL_Code.Text.Trim();
                                    sSea_POD_Code = pop_SEA_POD_Code.Text.Trim();
                                    sSea_POL = txt_SEA_POL_Name.Text.Trim();
                                    sSea_POD = txt_SEA_POD_Name.Text.Trim();
                                }

                                sResult = f_om_mail_log.save_Mail_Port_Log(sNew_MailSend_SN, txt_Subject.Text, sAir_POL_Code, sAir_POL, sAir_POD_Code, sAir_POD, sSea_POL_Code, sSea_POL, sSea_POD_Code, sSea_POD, sMailAddress, txt_MailFrom.Text, txt_EngName.Text);
                            }
                            Application.DoEvents();


                        }
                    }
                    dr_1.Close();

                }//===== if Check 된 그룹 메일만 전송 (그룹)
            }//===== for 문 (그룹)
            //====================================================================================================
            //====================================================================================================
            //===== 그룹 메일 발송 끝                        
            //====================================================================================================
            //====================================================================================================



            //====================================================================================================
            //====================================================================================================
            //===== 단일 선택 메일 발송 시작            
            //====================================================================================================
            //====================================================================================================
            //===== 메일 주소 선택된 수만큼 메일 전송
            for (int j = 0; j < grd_List_Select_View.DataRowCount; j++)
            {
                bCheck = (bool)grd_List_Select_View.GetRowCellValue(j, "select");
                if (bCheck == true)
                {
                    sPartnerName = grd_List_Select_View.GetRowCellValue(j, "ptn_name").ToString(); ;
                    sPIC = grd_List_Select_View.GetRowCellValue(j, "pic").ToString();
                    sMailAddress = grd_List_Select_View.GetRowCellValue(j, "email").ToString() ;
                                    
                                        
                    //===== 메일 내용
                    sOutlook_Body = "<font size=2 face=Tahoma>";

                    //===== 인사말
                    if (sPIC.Trim() != "")
                    {
                        sOutlook_Body = sOutlook_Body + " Dear " + sPIC + "<br/><br/>";             //===== PIC
                    }
                        
                    sOutlook_Body = sOutlook_Body + mem_Body.Text.Replace("\n", "<br/>");
                                       

                    if (chk_Sea_Data.Checked == true)
                    {

                        //===== Ocean Information Start ==============================================================================================================
                        sOutlook_Body = sOutlook_Body +
                        "<br/><br/>[ Ocean Information ]<br/><br>" +
                        "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>POL</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_SEA_POL_Name.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>POD</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_SEA_POD_Name.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>Comodity</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_SEA_Item.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                        "</table>" +
                        "<br/>" +
                        "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                             "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>O/F</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>20FT</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>40FT</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>40HQ</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Surcharges</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Free Time</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Validity</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>";

                        for (int i = 0; i <= grd_List_SEA_Rate_View.DataRowCount - 1; i++)
                        {

                            sfrt_name = grd_List_SEA_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                            s20ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "20ft").ToString().Trim();
                            s40ft = grd_List_SEA_Rate_View.GetRowCellValue(i, "40ft").ToString().Trim();
                            s40hq = grd_List_SEA_Rate_View.GetRowCellValue(i, "40hq").ToString().Trim();
                            ssur_charge = grd_List_SEA_Rate_View.GetRowCellValue(i, "sur_charge").ToString().Trim();
                            sfree_time = grd_List_SEA_Rate_View.GetRowCellValue(i, "free_time").ToString().Trim();
                            svalidity = grd_List_SEA_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                            sOutlook_Body = sOutlook_Body +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + sfrt_name + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + s20ft + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + s40ft + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + s40hq + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + ssur_charge + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sfree_time + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:120px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + svalidity + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>";
                        }


                        sOutlook_Body = sOutlook_Body +
                        "</table><br/>";

                        if (mem_SEA_Remark.Text.Trim() != "")
                        {
                            sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                            "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                              "<tr valign=top style='height:24.95pt;'>" +
                                "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left; text-valign:top'>" +
                                        "<font size=2 face=Tahoma>" + mem_SEA_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                                    "</p>" +
                                "</td>" +
                              "</tr>" +
                            "</table><br/>";
                        }
                        //===== Ocean Information End ==============================================================================================================

                    }

                    if (chk_Air_Data.Checked == true)
                    {
                        //===== Air Information Start ==============================================================================================================
                        sOutlook_Body = sOutlook_Body +
                        "<br/><br/>[ Air Information ]<br/><br>" +
                        "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>AOL</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_AIR_POL_Name.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>AOD</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_AIR_POD_Name.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>Comodity</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:740px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + txt_AIR_Item.Text + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>" +
                        "</table>" +
                        "<br/>" +
                        "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse'>" +
                             "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>A/F</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>MIN</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>N</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>45</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>100</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>300</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>500</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>1000</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>FSC</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Others</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Routing</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid;background:#C4D79B; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:center'>" +
                                        "<font size=2 face=Tahoma>Validity</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>";

                        for (int i = 0; i <= grd_List_AIR_Rate_View.DataRowCount - 1; i++)
                        {

                            sAfrt_name = grd_List_AIR_Rate_View.GetRowCellValue(i, "frt_name").ToString().Trim();
                            sAmin = grd_List_AIR_Rate_View.GetRowCellValue(i, "min").ToString().Trim();
                            sAn = grd_List_AIR_Rate_View.GetRowCellValue(i, "n").ToString().Trim();
                            sA45 = grd_List_AIR_Rate_View.GetRowCellValue(i, "45").ToString().Trim();
                            sA100 = grd_List_AIR_Rate_View.GetRowCellValue(i, "100").ToString().Trim();
                            sA300 = grd_List_AIR_Rate_View.GetRowCellValue(i, "300").ToString().Trim();
                            sA500 = grd_List_AIR_Rate_View.GetRowCellValue(i, "500").ToString().Trim();
                            sA1000 = grd_List_AIR_Rate_View.GetRowCellValue(i, "1000").ToString().Trim();
                            sAfsc = grd_List_AIR_Rate_View.GetRowCellValue(i, "fsc").ToString().Trim();
                            sAother = grd_List_AIR_Rate_View.GetRowCellValue(i, "other").ToString().Trim();
                            sArouting = grd_List_AIR_Rate_View.GetRowCellValue(i, "routing").ToString().Trim();
                            sAvalidity = grd_List_AIR_Rate_View.GetRowCellValue(i, "validity").ToString().Trim();

                            sOutlook_Body = sOutlook_Body +
                            "<tr style='height:24.95pt'>" +
                                "<td  nowrap style='width:100px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + sAfrt_name + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sAmin + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sAn + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sA45 + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sA100 + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sA300 + "</font>" +
                                    "</p>" +
                                "</td>" +

                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sA500 + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sA1000 + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sAfsc + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sAother + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:65px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:right'>" +
                                        "<font size=2 face=Tahoma>" + sArouting + "</font>" +
                                    "</p>" +
                                "</td>" +
                                "<td  nowrap style='width:90px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:20pt; padding:0cm 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left'>" +
                                        "<font size=2 face=Tahoma>" + sAvalidity + "</font>" +
                                    "</p>" +
                                "</td>" +
                            "</tr>";
                        }


                        sOutlook_Body = sOutlook_Body +
                        "</table><br/>";

                        if (mem_AIR_Remark.Text.Trim() != "")
                        {
                            sOutlook_Body = sOutlook_Body + " Remarks : <br/>" +
                            "<table border=0 cellspacing=0 cellpadding=0 style='width:840px;margin-left:-1.5pt;border-collapse:collapse;'>" +
                              "<tr valign=top style='height:24.95pt;'>" +
                                "<td  nowrap style='width:840px;border:windowtext 1pt; black 1.0pt;border-style:solid; height:100pt; padding:4.95pt 4.95pt 0cm 4.95pt;'>" +
                                    "<p align=center style='text-align:left; text-valign:top'>" +
                                        "<font size=2 face=Tahoma>" + mem_AIR_Remark.Text.Replace("\n", "<br/>") + "</font>" +
                                    "</p>" +
                                "</td>" +
                              "</tr>" +
                            "</table><br/>";
                        }
                        //===== Air Information End ==============================================================================================================
                    }

                    //===== Body과 맺음말 사이 띄우기
                    sOutlook_Body = sOutlook_Body + "<br/><br/>";

                    //===== 맺음말
                    sOutlook_Body = sOutlook_Body + mem_End.Text.Replace("\n", "<br/><br/>");

                    sOutlook_Body = sOutlook_Body + "<br/><br/>";

                    sOutlook_Body = sOutlook_Body + "</font>";

                    if (chk_Signature.Checked == true)
                    {                        
                        if (cbo_Signature.Text == "")
                        {
                            MessageBox.Show("서명이 선택되지 않았습니다.");
                        }
                        else
                        {
                            sOutlook_Body = sOutlook_Body + ReadSignature(cbo_Signature.Text); //===== 아웃룩 서명 추가
                        }
                    }

                    //===== 메일 검사 (사용 중지 / 발송 금지 체크)
                    sNot_Used = "N";
                    sNot_Send = "N";
                    dr_2 = f_om_ptn_mail_body.get_PTN_Mail_Body_1(sMailAddress, "");
                    if (dr_2.HasRows)
                    {
                        dr_2.Read();
                        //=====
                        if (dr_2["not_used"].ToString().Trim() == "Y")
                            sNot_Used = "Y";
                        if (dr_2["not_send"].ToString().Trim() == "Y")
                            sNot_Send = "Y";

                    }
                    dr_2.Close();

                    //===== 메일 발송 시작
                    if (sNot_Used == "N" && sNot_Send == "N")
                        sMail_Send_Result = Mail_Send_PTN(txt_MailFrom.Text, txt_EngName.Text, sMailAddress, sOutlook_Body, txt_Subject.Text, txt_Attach_File.Text);
                    else
                        sMail_Send_Result = "Error";

                    if (sMail_Send_Result == "OK")
                    {
                        lst_Log.Items.Add(sMailAddress + " : OK");
                    }
                    else
                    {
                        if (sNot_Used == "Y")
                            lst_Log.Items.Add(sMailAddress + " : 사용 중지 업체");
                        else if (sNot_Send == "Y")
                            lst_Log.Items.Add(sMailAddress + " : Auto Mail 발송 금지");
                        else
                            lst_Log.Items.Add(sMailAddress + " : Error");
                    }                

                    //===== 발송 메일 수량
                    iMailAddressCount++;
                  
                    txt_Total_Count.Text = iMailAddressCount.ToString() + "/" + iMailAddressTotalCount.ToString();

                    //===== 정상 메일인 경우에만 로그 저장
                    if (sMail_Send_Result == "OK")
                    {
                        string sSea_POL = "", sSea_POD = "", sAir_POL = "", sAir_POD = "";
                        string sAir_POL_Code = "", sAir_POD_Code = "", sSea_POL_Code = "", sSea_POD_Code = "";
                        //===== 메일 로그 저장                    
                        if (chk_Air_Data.Checked == true)
                        {
                            sAir_POL_Code = pop_AIR_POL_Code.Text.Trim();
                            sAir_POD_Code = pop_AIR_POD_Code.Text.Trim();
                            sAir_POL = txt_AIR_POL_Name.Text.Trim();
                            sAir_POD = txt_AIR_POD_Name.Text.Trim();
                        }

                        if (chk_Sea_Data.Checked == true)
                        {
                            sSea_POL_Code = pop_SEA_POL_Code.Text.Trim();
                            sSea_POD_Code = pop_SEA_POD_Code.Text.Trim();
                            sSea_POL = txt_SEA_POL_Name.Text.Trim();
                            sSea_POD = txt_SEA_POD_Name.Text.Trim();
                        }

                        sResult = f_om_mail_log.save_Mail_Port_Log(sNew_MailSend_SN, txt_Subject.Text, sAir_POL_Code, sAir_POL, sAir_POD_Code, sAir_POD, sSea_POL_Code, sSea_POL, sSea_POD_Code, sSea_POD, sMailAddress, txt_MailFrom.Text, txt_EngName.Text);
                    }                    

                    Application.DoEvents();
                       


                }//===== if Check 된 메일주소만 전송
            }//===== for 문
            //====================================================================================================
            //====================================================================================================
            //===== 단일 선택 메일 발송 끝            
            //====================================================================================================
            //====================================================================================================


            lst_Log.Items.Add(" ");
            lst_Log.Items.Add("...............................Mail Send End.............................");

            //===== 메일 내용 로그 저장
            Mail_Contents_Log_Save(sNew_MailSend_SN);
            Application.DoEvents();

            //XtraMessageBox.Show("Mail sending is completed! ", "[ Send ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

        }

        public static string Mail_Send_PTN(string sMailFrom, string sEngName, string sMailAddress, string sOutlook_Body, string sSubject, string sAttach_File)
        {          
            MailMessage mail = new MailMessage();            
          
            //===== 메일 송신자
            mail.From = new MailAddress(sMailFrom, sEngName, System.Text.Encoding.UTF8);                 

            //===== 메일 수신자
            mail.To.Add(sMailAddress);

            //===== 메일 제목
            mail.Subject = sSubject;

            mail.IsBodyHtml = true;

            mail.Body = sOutlook_Body;

            if (sAttach_File.Trim() != "")
            {
                System.Net.Mail.Attachment attachment;
                attachment = new System.Net.Mail.Attachment(@sAttach_File);
                mail.Attachments.Add(attachment);
            }



            //Attachment SendMail_Attach = new Attachment(new FileStream(@"D:\2021년 10월 4주차 물류동향 - [FORMAN].pdf", FileMode.Open, FileAccess.Read), "2021년 10월 4주차 물류동향 - [FORMAN].pdf"); //첨부파일            
            //mail.Attachments.Add(SendMail_Attach); //첨부파일추가 


            mail.BodyEncoding = System.Text.Encoding.UTF8;
            mail.SubjectEncoding = System.Text.Encoding.UTF8;

            //====[2020.10.26 메일플러그 측에서 설정 확인한 내용] - 로그인 정보 없이 전송
            SmtpClient SmtpServer = new SmtpClient("MA35.mailplug.co.kr", 25);
            SmtpServer.DeliveryMethod = SmtpDeliveryMethod.Network;
            //SmtpServer.Credentials = new System.Net.NetworkCredential("FORMAN_SYSTEM@iforman.co.kr", "!FORMAN_SYS");
            
            try
            {                
                SmtpServer.Send(mail);
                return "OK";
            }
            catch (SmtpException)
            {
                //=====                                
                return "ERROR";
            }
            finally
            {
                mail.Dispose();
            }

        }

        private void pop_Nation_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Nation_ID2_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID2.Properties.PopupControl = pop_Help1;
        }

        private void pop_Nation_ID3_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID3.Properties.PopupControl = pop_Help1;
        }

        private void pop_Nation_ID4_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Nation_ID4.Properties.PopupControl = pop_Help1;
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

        private void pop_Nation_ID2_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Nation_ID2.Text.Trim() == "")
            {
                txt_Nation_Name2.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_nation.get_Nation_1(pop_Nation_ID2.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Nation_Name2.Text = dr_1["NATION_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Nation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Nation_ID2.Text = "";
                txt_Nation_Name2.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Nation_ID3_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Nation_ID3.Text.Trim() == "")
            {
                txt_Nation_Name3.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_nation.get_Nation_1(pop_Nation_ID3.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Nation_Name3.Text = dr_1["NATION_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Nation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Nation_ID3.Text = "";
                txt_Nation_Name3.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Nation_ID4_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Nation_ID4.Text.Trim() == "")
            {
                txt_Nation_Name4.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_nation.get_Nation_1(pop_Nation_ID4.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Nation_Name4.Text = dr_1["NATION_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Nation Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Nation_ID4.Text = "";
                txt_Nation_Name4.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Nation_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();

            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE1 ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Nation_ID2_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();

            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE2 ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Nation_ID3_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();

            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE3 ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Nation_ID4_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_nation.get_Nation();

            grd_Help1_View.Columns[0].FieldName = "nation_id";
            grd_Help1_View.Columns[1].FieldName = "nation_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ NATION CODE4 ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                switch (lbl_Title.Text.Trim())
                {
                    case "[ NATION CODE1 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE2 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE3 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ NATION CODE4 ]": { search_Code_Grid_View("NATION_ID LIKE", "NATION_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ POD PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DEPARTURE PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ ARRIVAL PORT CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }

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
                case "[ NATION CODE1 ]": { pop_Nation_ID.Text = sCode; break; }
                case "[ NATION CODE2 ]": { pop_Nation_ID2.Text = sCode; break; }
                case "[ NATION CODE3 ]": { pop_Nation_ID3.Text = sCode; break; }
                case "[ NATION CODE4 ]": { pop_Nation_ID4.Text = sCode; break; }
                case "[ POL PORT CODE ]": { pop_SEA_POL_Code.Text = sCode; break; }
                case "[ POD PORT CODE ]": { pop_SEA_POD_Code.Text = sCode; break; }
                case "[ DEPARTURE PORT CODE ]": { pop_AIR_POL_Code.Text = sCode; break; }
                case "[ ARRIVAL PORT CODE ]": { pop_AIR_POD_Code.Text = sCode; break; }

                default: { break; }
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
                grd_Help1_DoubleClick(null, null);
        }

        private void chk_ALL_CheckedChanged(object sender, EventArgs e)
        {
            

            if (chk_ALL.Checked == true)
            {
                for (int i = 0; i < grd_List_Select_View.RowCount; i++)
                {
                    grd_List_Select_View.SetRowCellValue(i, "select", true);
                }
            }
            else
            {
                for (int i = 0; i < grd_List_Select_View.RowCount; i++)
                {
                    grd_List_Select_View.SetRowCellValue(i, "select", false);
                }
            }



            grd_List_Select_View.RefreshData();
            //grd_List_Select.RefreshDataSource();
        }

        private void cmd_Close1_Click_1(object sender, EventArgs e)
        {

            //=====
            pop_Help1.OwnerEdit.ClosePopup();
        }

        private void cmd_Log_Search_Click(object sender, EventArgs e)
        {
            string sSubject = "";
            string sAir_POL = "";
            string sAir_POD = "";
            string sSea_POL = "";
            string sSea_POD = "";
            string sReceiver_Email = "";
            string sSend_Email = "";
            string sSend_Name = "";
            string sSend_ID = "";
            string sSend_DT = "";
            string sDate1 = "", sDate2 = "";
            string sSend_No, sPartner_Name, sDest_Code, sRating, sLogSend_No;
            int iCount_No = 0;


            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Log.Clear();
            Application.DoEvents();

            sDate1 = dtm_Date1.Text.Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Replace("-", "").Replace("_", "");

            if (sDate1.Trim() == "" || sDate2.Trim() == "")
            {
                XtraMessageBox.Show("Send date is required...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

         

            SqlDataReader dr_1 = null;
            dr_1 = f_om_mail_log.get_Mail_Port_Log(sDate1.Trim(), sDate2.Trim());
            iCount_No = 1;
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSend_No = dr_1["SEND_NO"].ToString().Trim();
                    sSend_DT = dr_1["SEND_DT"].ToString().Trim();
                    sSend_Name = dr_1["SEND_NAME"].ToString().Trim();
                    sReceiver_Email = dr_1["RECEIVER_EMAIL"].ToString().Trim();
                    sPartner_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sDest_Code = dr_1["DEST_CODE"].ToString().Trim();

                    sSubject = dr_1["SUBJECT"].ToString().Trim();

                    sAir_POL = dr_1["AIR_POL_CODE"].ToString().Trim();
                    sAir_POD = dr_1["AIR_POD_CODE"].ToString().Trim();
                    sSea_POL = dr_1["SEA_POL_CODE"].ToString().Trim();
                    sSea_POD = dr_1["SEA_POD_CODE"].ToString().Trim();
                    
                    sSend_Email = dr_1["SEND_EMAIL"].ToString().Trim();                    
                    sSend_ID = dr_1["SEND_ID"].ToString().Trim();

                    sLogSend_No = dr_1["LOG_SEND_NO"].ToString().Trim();

                    if(dr_1["RATING"].ToString().Trim()=="Y")
                        sRating = "OK";
                    else
                        sRating = "";
                                       
                    //=====
                    main_Display_DataSet(iCount_No, sSubject, sAir_POL, sAir_POD, sSea_POL, sSea_POD, sReceiver_Email, sSend_Email, sSend_Name, sSend_ID, sSend_DT, sSend_No, sPartner_Name, sDest_Code, sRating, sLogSend_No);
                    iCount_No++;
                }
            }
            dr_1.Close();
            grd_List_Log.DataSource = _tbl_Mail_Log;
            grd_List_Log_View.RefreshData();
            grd_List_Log.RefreshDataSource();
            grd_List_Log_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

        }

        private void main_Display_DataSet(int sArg_Count_No, string sArg_Subject, string sArg_Air_POL, string sArg_Air_POD, string sArg_Sea_POL, string sArg_Sea_POD,
                                          string sArg_Receiver_Email, string sArg_Send_Email, string sArg_end_Name, string sArg_Send_ID, string sArg_Send_DT,
                                          string sArg_Send_No, string sArg_Partner_Name, string sArg_Dest_Code, string sArg_Rating, string sArg_LogSend_No)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Log.NewRow();
            dt_row["count_no"] = sArg_Count_No;
            dt_row["subject"] = sArg_Subject;
            dt_row["air_pol"] = sArg_Air_POL;
            dt_row["air_pod"] = sArg_Air_POD;
            dt_row["sea_pol"] = sArg_Sea_POL;
            dt_row["sea_pod"] = sArg_Sea_POD;
            dt_row["receiver_email"] = sArg_Receiver_Email;
            dt_row["send_email"] = sArg_Send_Email;
            dt_row["send_name"] = sArg_end_Name;
            dt_row["send_id"] = sArg_Send_ID;            

            if (sArg_Send_DT.Length == 8)
                dt_row["send_dt"] = Common.convert_8_DateTime(sArg_Send_DT);
            else
                dt_row["send_dt"] = sArg_Send_DT;

            dt_row["send_no"] = sArg_Send_No;
            dt_row["ptn_name"] = sArg_Partner_Name;
            dt_row["dest_code"] = sArg_Dest_Code;
            dt_row["rating"] = sArg_Rating;
            if (sArg_LogSend_No != "")
                dt_row["contents"] = Properties.Resources.mail_blue;                       

            dt_row["logsend_no"] = sArg_LogSend_No;

            _tbl_Mail_Log.Rows.Add(dt_row);
        }

        private void grd_List_Group_View_Click(object sender, EventArgs e)
        {
            int iRowHandle, iSEQ;
            string sPtn_Name, sNation_ID, sPIC, sEmail, sGroup_ID;
            string sSeq;

            //=====
            iRowHandle = grd_List_Group_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {

                //===== Group ID에 해당하는 메일 주소 가져오기                
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                _tbl_Group_Mail_Address.Clear(); Application.DoEvents();
                grd_List_Group_Mail.DataSource = null; Application.DoEvents();

                //=====                             
                sGroup_ID = grd_List_Group_View.GetRowCellValue(iRowHandle, "group_mail_id").ToString();

                //=====
                SqlDataReader dr_1 = null;
                iSEQ = 1;
                dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sGroup_ID, "");
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (iSEQ++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");
                        sPtn_Name = dr_1["ptn_name"].ToString().Trim();
                        sPIC = dr_1["pic"].ToString().Trim();
                        sEmail = dr_1["email"].ToString().Trim();

                        //=====
                        Group_Mail_Display_DataSet(sSeq, sPtn_Name, sPIC, sEmail);
                    }
                }
                dr_1.Close();
                grd_List_Group_Mail.DataSource = _tbl_Group_Mail_Address;
                grd_List_Group_Mail_View.RefreshData();
                grd_List_Group_Mail.RefreshDataSource();
                grd_List_Group_Mail_View.FocusedRowHandle = 0;

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
        }

        private void Group_Mail_Display_DataSet(string sArg_SEQ, string sArg_Ptn_Name, string sArg_PIC, string sArg_Email)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Group_Mail_Address.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["ptn_name"] = sArg_Ptn_Name;
            dt_row["pic"] = sArg_PIC;       
            dt_row["email"] = sArg_Email;

            _tbl_Group_Mail_Address.Rows.Add(dt_row);
        }

        private void cmd_Quit_2_Click(object sender, EventArgs e)
        {
            pnl_Mail_Form_Search.Visible = false;
        }

        private void chk_All_Data_CheckedChanged(object sender, EventArgs e)
        {
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form.Clear(); Application.DoEvents();
            grd_List_Mail_Form.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            if (chk_All_Data.Checked == true)
                dr_1 = f_om_mail_body.get_Mail_Body_All("");
            else
                dr_1 = f_om_mail_body.get_Mail_Body("");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form.DataSource = _tbl_Mail_Form;
            grd_List_Mail_Form_View.RefreshData();
            grd_List_Mail_Form.RefreshDataSource();
            grd_List_Mail_Form_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }        

        private void cmd_Search_Click(object sender, EventArgs e)
        {            
            //=====
            display_Mail_Form_Pannel();          
        }

        private void pnl_Mail_Form_Search_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Mail_Form_Search_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Form_Search.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Form_Search.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void grd_List_Mail_Form_View_DoubleClick(object sender, EventArgs e)
        {
            int iRowHandle;
            string sMail_Seq, sW_ID, sMail_Memo;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            Application.DoEvents();

            //=====
            iRowHandle = grd_List_Mail_Form_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                sMail_Memo = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "mail_memo").ToString();
                sMail_Seq = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "mail_seq").ToString();
                sW_ID = grd_List_Mail_Form_View.GetRowCellValue(iRowHandle, "w_id").ToString();

                //=====

                if (Common.comVarUserID == sW_ID)
                {
                    txt_Mail_Form_Name.ForeColor = Color.Black;
                    txt_W_ID.ForeColor = Color.Black;

                    cmd_Delete.Enabled = true;
                }
                else
                {
                    txt_Mail_Form_Name.ForeColor = Color.Red;
                    txt_W_ID.ForeColor = Color.Red;

                    cmd_Delete.Enabled = false;
                }

                //=====
                txt_Mail_Form_Name.Text = sMail_Memo;                
                txt_W_ID.Text = sW_ID;
                txt_Mail_Seq.Text = sMail_Seq;
                

                //=====
                display_Body_Message(sMail_Seq, sW_ID);

                //=====
                fun_Rate_Part_Clear();

                //=====
                display_SEA_Rate(sMail_Seq, sW_ID);

                //=====
                display_AIR_Rate(sMail_Seq, sW_ID);

                //=====
                pnl_Mail_Form_Search.Visible = false;

            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_Subject.Text = ""; 
            mem_Body.Text = ""; 
            mem_End.Text = "";

            fun_Rate_Part_Clear();
           
            txt_Mail_Form_Name.ForeColor = Color.Black;
            txt_W_ID.ForeColor = Color.Black;
          
            //=====
            txt_Mail_Form_Name.Text = "";
            txt_Mail_Seq.Text = "";
            txt_W_ID.Text = "";
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sMail_Memo, sMail_Seq, sW_ID, sSeq;
            int iSEQ;
            
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Mail_Form_Save.Clear(); Application.DoEvents();
            grd_List_Mail_Form_Save.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;

            //===== 본인 자료에만 업데이트 할 수 있음
            dr_1 = f_om_mail_body.get_Mail_Body("");

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sMail_Memo = dr_1["MAIL_MEMO"].ToString().Trim();
                    sMail_Seq = dr_1["MAIL_SEQ"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();

                    //=====
                    Mail_Form_Save_Display_DataSet(sSeq, sMail_Memo, sMail_Seq, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Mail_Form_Save.DataSource = _tbl_Mail_Form_Save;
            grd_List_Mail_Form_Save_View.RefreshData();
            grd_List_Mail_Form_Save.RefreshDataSource();
            grd_List_Mail_Form_Save_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();


            pnl_Mail_Form_Save.Location = new Point(440, 131);
            pnl_Mail_Form_Save.Visible = true;
        }

        private void Mail_Form_Save_Display_DataSet(string sArg_SEQ, string sMail_Memo, string sMail_Seq, string sArg_W_ID)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Mail_Form_Save.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["mail_memo"] = sMail_Memo;
            dt_row["mail_seq"] = sMail_Seq;
            dt_row["w_id"] = sArg_W_ID;

            _tbl_Mail_Form_Save.Rows.Add(dt_row);
        }

        private void pnl_Mail_Form_Save_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
        }

        private void pnl_Mail_Form_Save_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Form_Save.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Form_Save.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Quit_3_Click(object sender, EventArgs e)
        {
            pnl_Mail_Form_Save.Visible = false;
        }

        private void cmd_Form_Save_Click(object sender, EventArgs e)
        {
            int iRowHandle, iTemp_No;
            string sMail_Seq, sMail_Memo, sTemp_No;

            //=====
            SqlDataReader dr_1 = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;
            Application.DoEvents();

            //=====
            iRowHandle = grd_List_Mail_Form_Save_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                sMail_Memo = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "mail_memo").ToString().Trim();
                sMail_Seq = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "mail_seq").ToString().Trim();
                //sW_ID = grd_List_Mail_Form_Save_View.GetRowCellValue(iRowHandle, "w_id").ToString();

                if (sMail_Memo == "")
                {
                    XtraMessageBox.Show("You have to Insert Mail Form Name...! ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                
                if(sMail_Seq=="")
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Do you want to create new Mail Form...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }

                    //===== Mail Seq 생성
                    dr_1 = f_om_mail_body.get_Mail_Body_Mail_Seq("");
                    if (dr_1.HasRows)
                    {
                        dr_1.Read();
                        //=====
                        sTemp_No = dr_1["MAIL_SEQ"].ToString().Trim();
                        iTemp_No = int.Parse(sTemp_No) + 1;
                        if (iTemp_No > 99)
                        {
                            sTemp_No = iTemp_No.ToString();
                        }
                        else if (iTemp_No > 9)
                        {
                            sTemp_No = "0" + iTemp_No.ToString();
                        }
                        else
                        {
                            sTemp_No = "00" + iTemp_No.ToString();
                        }

                        sMail_Seq = sTemp_No;

                    }
                    else
                    {
                        sMail_Seq = "001";
                    }
                    
                }              
                else
                {
                    //=====
                    DialogResult sYesNo = XtraMessageBox.Show("Do you want to overwrite the existing Mail Form...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                    if (sYesNo.ToString() == "Cancel")
                    {
                        return;
                    }
                }
                Mail_Form_Save(sMail_Memo, sMail_Seq);

            }
            else
            {
                XtraMessageBox.Show("Select the Mail Form to save... ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void cmd_New_Add_Click(object sender, EventArgs e)
        {
            int iHandle, iRowHandle;
            string  sSeq;

            grd_List_Mail_Form_Save_View.AddNewRow();
            iHandle = grd_List_Mail_Form_Save_View.GetRowHandle(grd_List_Mail_Form_Save_View.DataRowCount);                                       
            grd_List_Mail_Form_Save_View.SetRowCellValue(iHandle, grd_List_Mail_Form_Save_View.Columns["w_id"], Common.comVarUserID);
            sSeq = (grd_List_Mail_Form_Save_View.DataRowCount+1).ToString();
            grd_List_Mail_Form_Save_View.SetRowCellValue(iHandle, grd_List_Mail_Form_Save_View.Columns["seq"], Int32.Parse(sSeq).ToString("00"));     
            grd_List_Mail_Form_Save_View.RefreshData();
           
            iRowHandle = grd_List_Mail_Form_Save_View.DataRowCount-1;
            grd_List_Mail_Form_Save_View.FocusedRowHandle = iRowHandle;

            Application.DoEvents();
        }
        
        private void Mail_Form_Save(string sArg_Mail_Memo, string sArg_Mail_Seq)
        {
            //=====
            int iRowHandle, i_RowCount;
            string sResult;
            string sPOL, sPOD, sItem, sRemark, sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;
            string sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting;
            string sSEA_POL_Code, sSEA_POD_Code, sAIR_POL_Code, sAIR_POD_Code;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====  [ Greetings + Body ] & [Last Greetings ] Data 저장 ======
            //=====
            sResult = f_om_mail_body.delete_PTN_Mail_Body_Mail_Seq(sArg_Mail_Seq);

            //=====
            sResult = f_om_mail_body.save_Mail_Body_Mail_Seq(txt_Subject.Text.Trim(), mem_Body.Text.Trim(), mem_End.Text.Trim(), sArg_Mail_Memo, sArg_Mail_Seq);


            //==================================================================
            //===== SEA Rate 저장
            sSEA_POL_Code = pop_SEA_POL_Code.Text.Trim();
            sSEA_POD_Code = pop_SEA_POD_Code.Text.Trim();

            sPOL = txt_SEA_POL_Name.Text.Trim(); if (sPOL.Length > 60) sPOL = sPOL.Substring(0, 60);
            sPOD = txt_SEA_POD_Name.Text.Trim(); if (sPOD.Length > 60) sPOL = sPOD.Substring(0, 60);
            sItem = txt_SEA_Item.Text.Trim(); if (sItem.Length > 100) sItem = sItem.Substring(0, 100);
            sRemark = mem_SEA_Remark.Text.Trim(); if (sRemark.Length > 1000) sRemark = sRemark.Substring(0, 1000);

            sResult = f_om_mail_rate_sea_main.delete_PTN_Mail_Mail_Rate_SEA_Main_Mail_Seq(sArg_Mail_Seq);

            sResult = f_om_mail_rate_sea_main.save_Mail_Rate_SEA_Main_Mail_Port_Seq(sSEA_POL_Code, sSEA_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Mail_Seq);

            //=====
            sResult = f_om_mail_rate_sea_sub.delete_PTN_Mail_Mail_Rate_SEA_Sub_Mail_Seq(sArg_Mail_Seq);

            i_RowCount = 0;
            for (int i = 0; i <= grd_List_SEA_Rate_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_SEA_Rate_View.GetRowHandle(i);

                i_RowCount++;
                sSeq = i_RowCount.ToString("00").ToString();

                sFRT_Name = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "frt_name").ToString().Trim(); if (sFRT_Name.Length > 30) sFRT_Name = sFRT_Name.Substring(0, 30);
                sC_20 = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "20ft").ToString().Trim(); if (sC_20.Length > 10) sC_20 = sC_20.Substring(0, 10);
                sC_40 = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "40ft").ToString().Trim(); if (sC_40.Length > 10) sC_40 = sC_40.Substring(0, 10);
                sC_40hq = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "40hq").ToString().Trim(); if (sC_40hq.Length > 10) sC_40hq = sC_40hq.Substring(0, 10);
                sSur_charge = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "sur_charge").ToString().Trim(); if (sSur_charge.Length > 10) sSur_charge = sSur_charge.Substring(0, 10);
                sFree_Time = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "free_time").ToString().Trim(); if (sFree_Time.Length > 3) sFree_Time = sFree_Time.Substring(0, 3);
                sValidity = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "validity").ToString().Trim(); if (sValidity.Length > 15) sValidity = sValidity.Substring(0, 15);

                sResult = f_om_mail_rate_sea_sub.save_Mail_Rate_SEA_Sub_Mail_Seq(sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity, sArg_Mail_Seq);
            }

            //==================================================================
            //===== AIR Rate 저장
            sAIR_POL_Code = pop_AIR_POL_Code.Text.Trim();
            sAIR_POD_Code = pop_AIR_POD_Code.Text.Trim();

            sPOL = txt_AIR_POL_Name.Text.Trim(); if (sPOL.Length > 60) sPOL = sPOL.Substring(0, 60);
            sPOD = txt_AIR_POD_Name.Text.Trim(); if (sPOD.Length > 60) sPOL = sPOD.Substring(0, 60);
            sItem = txt_AIR_Item.Text.Trim(); if (sItem.Length > 100) sItem = sItem.Substring(0, 100);
            sRemark = mem_AIR_Remark.Text.Trim(); if (sRemark.Length > 1000) sRemark = sRemark.Substring(0, 1000);

            sResult = f_om_mail_rate_air_main.delete_PTN_Mail_Mail_Rate_AIR_Main_Mail_Seq(sArg_Mail_Seq);

            sResult = f_om_mail_rate_air_main.save_Mail_Rate_AIR_Main_Mail_Port_Seq(sAIR_POL_Code, sAIR_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Mail_Seq);

            //==
            sResult = f_om_mail_rate_air_sub.delete_PTN_Mail_Mail_Rate_AIR_Sub_Mail_Seq(sArg_Mail_Seq);

            i_RowCount = 0;
            for (int i = 0; i <= grd_List_AIR_Rate_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_AIR_Rate_View.GetRowHandle(i);

                i_RowCount++;
                sSeq = i_RowCount.ToString("00").ToString();

                sFRT_Name = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "frt_name").ToString().Trim(); if (sFRT_Name.Length > 30) sFRT_Name = sFRT_Name.Substring(0, 30);
                sMIN = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "min").ToString().Trim(); if (sMIN.Length > 10) sMIN = sMIN.Substring(0, 10);
                sN = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "n").ToString().Trim(); if (sN.Length > 10) sN = sN.Substring(0, 10);
                s45 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "45").ToString().Trim(); if (s45.Length > 10) s45 = s45.Substring(0, 10);
                s100 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "100").ToString().Trim(); if (s100.Length > 10) s100 = s100.Substring(0, 10);
                s300 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "300").ToString().Trim(); if (s300.Length > 10) s300 = s300.Substring(0, 10);
                s500 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "500").ToString().Trim(); if (s500.Length > 10) s500 = s500.Substring(0, 10);
                s1000 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "1000").ToString().Trim(); if (s1000.Length > 10) s1000 = s1000.Substring(0, 10);
                sFSC = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "fsc").ToString().Trim(); if (sFSC.Length > 10) sFSC = sFSC.Substring(0, 10);
                sOther = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "other").ToString().Trim(); if (sOther.Length > 10) sOther = sOther.Substring(0, 10);
                sRouting = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "routing").ToString().Trim(); if (sRouting.Length > 10) sRouting = sRouting.Substring(0, 10);
                sValidity = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "validity").ToString().Trim(); if (sValidity.Length > 15) sValidity = sValidity.Substring(0, 15);

                sResult = f_om_mail_rate_air_sub.save_Mail_Rate_AIR_Sub_Mail_Seq(sSeq, sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity, sArg_Mail_Seq);
            }

            pnl_Mail_Form_Save.Visible = false;

            XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        //===== 메일 발송시 발송 내용 저장
        private void Mail_Contents_Log_Save(string sArg_Send_No)
        {
            //=====
            int iRowHandle, i_RowCount;
            string sResult;
            string sPOL, sPOD, sItem, sRemark, sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity;
            string sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting;
            string sSEA_POL_Code, sSEA_POD_Code, sAIR_POL_Code, sAIR_POD_Code;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====  [ Greetings + Body ] & [Last Greetings ] Data 저장 ======           

            sResult = f_om_mail_sendlog_body.save_Mail_Body_Mail_Seq(txt_Subject.Text.Trim(), mem_Body.Text.Trim(), mem_End.Text.Trim(), sArg_Send_No);


            //==================================================================
            //===== SEA Rate 저장
            sSEA_POL_Code = pop_SEA_POL_Code.Text.Trim();
            sSEA_POD_Code = pop_SEA_POD_Code.Text.Trim();

            sPOL = txt_SEA_POL_Name.Text.Trim(); if (sPOL.Length > 60) sPOL = sPOL.Substring(0, 60);
            sPOD = txt_SEA_POD_Name.Text.Trim(); if (sPOD.Length > 60) sPOL = sPOD.Substring(0, 60);
            sItem = txt_SEA_Item.Text.Trim(); if (sItem.Length > 100) sItem = sItem.Substring(0, 100);
            sRemark = mem_SEA_Remark.Text.Trim(); if (sRemark.Length > 1000) sRemark = sRemark.Substring(0, 1000);

            sResult = f_om_mail_sendlog_rate_sea_main.save_Mail_Rate_SEA_Main_Mail_Port_Seq(sSEA_POL_Code, sSEA_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Send_No);           

            i_RowCount = 0;
            for (int i = 0; i <= grd_List_SEA_Rate_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_SEA_Rate_View.GetRowHandle(i);

                i_RowCount++;
                sSeq = i_RowCount.ToString("00").ToString();

                sFRT_Name = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "frt_name").ToString().Trim(); if (sFRT_Name.Length > 30) sFRT_Name = sFRT_Name.Substring(0, 30);
                sC_20 = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "20ft").ToString().Trim(); if (sC_20.Length > 10) sC_20 = sC_20.Substring(0, 10);
                sC_40 = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "40ft").ToString().Trim(); if (sC_40.Length > 10) sC_40 = sC_40.Substring(0, 10);
                sC_40hq = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "40hq").ToString().Trim(); if (sC_40hq.Length > 10) sC_40hq = sC_40hq.Substring(0, 10);
                sSur_charge = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "sur_charge").ToString().Trim(); if (sSur_charge.Length > 10) sSur_charge = sSur_charge.Substring(0, 10);
                sFree_Time = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "free_time").ToString().Trim(); if (sFree_Time.Length > 3) sFree_Time = sFree_Time.Substring(0, 3);
                sValidity = grd_List_SEA_Rate_View.GetRowCellValue(iRowHandle, "validity").ToString().Trim(); if (sValidity.Length > 15) sValidity = sValidity.Substring(0, 15);

                sResult = f_om_mail_sendlog_rate_sea_sub.save_Mail_Rate_SEA_Sub_Mail_Seq(sSeq, sFRT_Name, sC_20, sC_40, sC_40hq, sSur_charge, sFree_Time, sValidity, sArg_Send_No);
            }

            //==================================================================
            //===== AIR Rate 저장
            sAIR_POL_Code = pop_AIR_POL_Code.Text.Trim();
            sAIR_POD_Code = pop_AIR_POD_Code.Text.Trim();

            sPOL = txt_AIR_POL_Name.Text.Trim(); if (sPOL.Length > 60) sPOL = sPOL.Substring(0, 60);
            sPOD = txt_AIR_POD_Name.Text.Trim(); if (sPOD.Length > 60) sPOL = sPOD.Substring(0, 60);
            sItem = txt_AIR_Item.Text.Trim(); if (sItem.Length > 100) sItem = sItem.Substring(0, 100);
            sRemark = mem_AIR_Remark.Text.Trim(); if (sRemark.Length > 1000) sRemark = sRemark.Substring(0, 1000);

            sResult = f_om_mail_sendlog_rate_air_main.save_Mail_Rate_AIR_Main_Mail_Port_Seq(sAIR_POL_Code, sAIR_POD_Code, sPOL, sPOD, sItem, sRemark, sArg_Send_No);           

            i_RowCount = 0;
            for (int i = 0; i <= grd_List_AIR_Rate_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_AIR_Rate_View.GetRowHandle(i);

                i_RowCount++;
                sSeq = i_RowCount.ToString("00").ToString();

                sFRT_Name = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "frt_name").ToString().Trim(); if (sFRT_Name.Length > 30) sFRT_Name = sFRT_Name.Substring(0, 30);
                sMIN = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "min").ToString().Trim(); if (sMIN.Length > 10) sMIN = sMIN.Substring(0, 10);
                sN = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "n").ToString().Trim(); if (sN.Length > 10) sN = sN.Substring(0, 10);
                s45 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "45").ToString().Trim(); if (s45.Length > 10) s45 = s45.Substring(0, 10);
                s100 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "100").ToString().Trim(); if (s100.Length > 10) s100 = s100.Substring(0, 10);
                s300 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "300").ToString().Trim(); if (s300.Length > 10) s300 = s300.Substring(0, 10);
                s500 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "500").ToString().Trim(); if (s500.Length > 10) s500 = s500.Substring(0, 10);
                s1000 = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "1000").ToString().Trim(); if (s1000.Length > 10) s1000 = s1000.Substring(0, 10);
                sFSC = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "fsc").ToString().Trim(); if (sFSC.Length > 10) sFSC = sFSC.Substring(0, 10);
                sOther = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "other").ToString().Trim(); if (sOther.Length > 10) sOther = sOther.Substring(0, 10);
                sRouting = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "routing").ToString().Trim(); if (sRouting.Length > 10) sRouting = sRouting.Substring(0, 10);
                sValidity = grd_List_AIR_Rate_View.GetRowCellValue(iRowHandle, "validity").ToString().Trim(); if (sValidity.Length > 15) sValidity = sValidity.Substring(0, 15);

                sResult = f_om_mail_sendlog_rate_air_sub.save_Mail_Rate_AIR_Sub_Mail_Seq(sSeq, sFRT_Name, sMIN, sN, s45, s100, s300, s500, s1000, sFSC, sOther, sRouting, sValidity, sArg_Send_No);
            }

            pnl_Mail_Form_Save.Visible = false;

            XtraMessageBox.Show("Save Completed...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            DialogResult sYesNo = XtraMessageBox.Show("Do you want to delete Mail Form...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            Mail_Form_Delete(txt_Mail_Seq.Text.Trim());
        }

        private void Mail_Form_Delete(string sArg_Mail_Seq)
        {
            //=====           
            string sResult;
          
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
        
            //===== 삭제
            sResult = f_om_mail_body.delete_PTN_Mail_Body_Mail_Seq(sArg_Mail_Seq);
           
            sResult = f_om_mail_rate_sea_main.delete_PTN_Mail_Mail_Rate_SEA_Main_Mail_Seq(sArg_Mail_Seq);
            //=====
            sResult = f_om_mail_rate_sea_sub.delete_PTN_Mail_Mail_Rate_SEA_Sub_Mail_Seq(sArg_Mail_Seq);

            sResult = f_om_mail_rate_air_main.delete_PTN_Mail_Mail_Rate_AIR_Main_Mail_Seq(sArg_Mail_Seq);
        
            sResult = f_om_mail_rate_air_sub.delete_PTN_Mail_Mail_Rate_AIR_Sub_Mail_Seq(sArg_Mail_Seq);

            cmd_New_Click(null, null);

            XtraMessageBox.Show("Delete Completed...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            
            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_Pol_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_SEA_POL_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_SEA_POL_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_SEA_POL_Code.Text.Trim() == "")
            {
                txt_SEA_POL_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_sea_port.get_SEA_Port_1(pop_SEA_POL_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_SEA_POL_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_SEA_POL_Code.Text = "";
                txt_SEA_POL_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_SEA_POL_Code_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POL PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_SEA_POD_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_SEA_POD_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_SEA_POD_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_SEA_POD_Code.Text.Trim() == "")
            {
                txt_SEA_POD_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_sea_port.get_SEA_Port_1(pop_SEA_POD_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_SEA_POD_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_SEA_POD_Code.Text = "";
                txt_SEA_POD_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_SEA_POD_Code_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_sea_port.get_SEA_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ POD PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_AIR_POL_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_AIR_POL_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_AIR_POL_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_AIR_POL_Code.Text.Trim() == "")
            {
                txt_AIR_POL_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_air_port.get_AIR_Port_1(pop_AIR_POL_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_AIR_POL_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_AIR_POL_Code.Text = "";
                txt_AIR_POL_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_AIR_POL_Code_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ DEPARTURE PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_AIR_POD_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_AIR_POD_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_AIR_POD_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_AIR_POD_Code.Text.Trim() == "")
            {
                txt_AIR_POD_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_air_port.get_AIR_Port_1(pop_AIR_POD_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_AIR_POD_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_AIR_POD_Code.Text = "";
                txt_AIR_POD_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_AIR_POD_Code_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ ARRIVAL PORT CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void grd_List_Log_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sSend_No, sField_Name, sLogsend_No;
            
            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            //=====
            iRowHandle = grd_List_Log_View.FocusedRowHandle;
            sField_Name = grd_List_Log_View.FocusedColumn.FieldName;

            if (iRowHandle >= 0)
            {
                sSend_No = grd_List_Log_View.GetRowCellValue(iRowHandle, "send_no").ToString();
                sLogsend_No = grd_List_Log_View.GetRowCellValue(iRowHandle, "logsend_no").ToString();

                if (sField_Name == "contents")
                {
                    if (sLogsend_No != "")
                    {
                        pnl_Mail_Log_Form.Location = new Point(100, 100);
                        pnl_Mail_Log_Form.Visible = true;

                        txt_Send_No_2.Text = sSend_No;

                        display_Body_Message_Log(sSend_No);

                        fun_Rate_Part_Log_Clear();

                        display_SEA_Rate_Log(sSend_No);

                        display_AIR_Rate_Log(sSend_No);
                    }
                   
                }
                else
                {
                    //=====                    
                    frmPTN_Rating_Port_2 _frm = new frmPTN_Rating_Port_2();
                    _frm.MdiParent = this.MdiParent;
                    _frm.Show();
                    _frm.txt_Send_No.Text = sSend_No;
                    _frm.rad_Send_No.Checked = true;
                    _frm.cmd_Search_Click(null, null);
                }
            }
        }        

        private void tab_Main_SelectedPageChanged(object sender, DevExpress.XtraTab.TabPageChangedEventArgs e)
        {
            if(pop_SEA_POL_Code.Text != "" ||  pop_SEA_POD_Code.Text != "")
            {
                chk_Sea_Data.Checked = true;
            }
            else
            {
                chk_Sea_Data.Checked = false;
            }

            if(pop_AIR_POL_Code.Text != "" || pop_AIR_POD_Code.Text != "")
            {
                chk_Air_Data.Checked = true;
            }
            else
            {
                chk_Air_Data.Checked = false;
            }

        }

        private void cmd_Log_Close_Click(object sender, EventArgs e)
        {
            pnl_Mail_Log_Form.Visible = false;
        }

        private void pnl_Mail_Log_Form_MouseDown(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left) PanelMouseDownLocation = e.Location;
       
            
        }

        private void pnl_Mail_Log_Form_MouseMove(object sender, MouseEventArgs e)
        {
            //=====
            if (e.Button == MouseButtons.Left)
            {
                pnl_Mail_Log_Form.Left += e.X - PanelMouseDownLocation.X;
                pnl_Mail_Log_Form.Top += e.Y - PanelMouseDownLocation.Y;
            }
        }

        private void cmd_Attach_File_Click(object sender, EventArgs e)
        {
           
            OpenFileDialog _fileDialog = new OpenFileDialog();
            _fileDialog.Title = "[ Attach File ]";
            _fileDialog.Filter = "All File|*.*";

            if (_fileDialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
              
                txt_Attach_File.Text = _fileDialog.FileName;
                //txt_Attach_File.Text = _fileDialog.SafeFileName;

            }
           
        }


    }
}