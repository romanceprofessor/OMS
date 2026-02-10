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
using System.Runtime.InteropServices;
using System.IO;
using NPOI.SS.UserModel;
using NPOI.HSSF.UserModel;
using System.Globalization;

namespace OMS.Form
{
    public partial class frmPTN_MNG_4 : DevExpress.XtraEditors.XtraForm
    {       

        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Partner = new DataTable();
        string DefaultType = "1";
         
       

        //[DllImport("user32.dll")]
        //static extern IntPtr GetFocus();
      
        //public static extern int GetDlgCtrlID(IntPtr hwndCtl);


        public frmPTN_MNG_4()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
            CreateTable_Partner();

            if (Common.comVarUserDEPT == "영업팀")
            {
                DefaultType = "2";
            }else if(Common.comVarUserDEPT == "해외영업팀" ){
                DefaultType = "1";
            }
            
        }

        private void CreateTable()
        {
            //=====
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));
            _tbl.Columns.Add("ptn_name", typeof(string));

            _tbl.Columns.Add("dest_code", typeof(string));
            _tbl.Columns.Add("sRepresent", typeof(string));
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
            _tbl.Columns.Add("check_none", typeof(string)); //===== 파트너 네트워크 선택이 안된 건
            _tbl.Columns.Add("not_used", typeof(string));
            _tbl.Columns.Add("not_send", typeof(string));

            _tbl.Columns.Add("group_data", typeof(string));

            _tbl.Columns.Add("pic", typeof(string));
            _tbl.Columns.Add("email", typeof(string));
        }

        private void CreateTable_Partner()
        {
            //=====           
            _tbl_Partner.Columns.Add("ptn_name", typeof(string));           
        }

        private void pop_POD_Properties_Popup(object sender, EventArgs e)
        {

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
            txt_PIC.Text = ""; txt_EMail.Text = "";

            Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult, sCheck_Update;
            string sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail;
            string sDest_Code, sDest_Name, sFlogis_ID, sFlogis_Name, sChk_WCA, sChk_WPA, sChk_CQR, sChk_PFI, sChk_AA, sChk_PPL, sChk_CLN, sChk_JCNET, sChk_Not_Send, sChk_Not_Used, sGroup_Data, sRep;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" || pop_Nation_ID.Text.Trim() == "" || txt_Nation_Name.Text.Trim() == ""  
                || txt_PIC.Text.Trim() == "" || txt_EMail.Text.Trim() == "")
            {
                XtraMessageBox.Show("저장 조건이 충분하지 않습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            sCheck_Update = "N";
            SqlDataReader dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_1(txt_EMail.Text.Trim(), DefaultType);
            if (dr_1.HasRows)
            {
                dr_1.Close();               
                DialogResult sYesNo2 = XtraMessageBox.Show("동일한 EMail 주소가 존재합니다. 자료를 업데이트 할까요 ?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo2.ToString() == "Cancel")
                {
                    txt_EMail.Focus();
                    return;
                }
                else
                {
                    sCheck_Update = "Y";
                }
            }
            dr_1.Close();

            //if(!IsValidEmail(txt_EMail.Text.Trim()))
            //{
            //    XtraMessageBox.Show("이메일 주소 형식이 잘못되었습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            //    txt_EMail.Focus();
            //    return;
            //}

            if (sCheck_Update == "N")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            
            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();
            sNation_ID = pop_Nation_ID.Text.Trim();
            sNation_Name = txt_Nation_Name.Text.Trim();
            sDest_Code = pop_Dest_Code.Text.Trim();
            sDest_Name = txt_Dest_Name.Text.Trim();
            sFlogis_ID = pop_Flogis_ID.Text.Trim();
            sFlogis_Name = txt_Flogis_Name.Text.Trim();

            sGroup_Data = txt_Group_Data.Text.Trim();

            if (chk_represent.Checked == true)
                sRep = "Y";
            else
                sRep = "";

            if (chk_WCA.Checked == true)
                sChk_WCA = "Y";
            else
                sChk_WCA = "";

            if (chk_WPA.Checked == true)
                sChk_WPA = "Y";
            else
                sChk_WPA = "";

            if (chk_CQR.Checked == true)
                sChk_CQR = "Y";
            else
                sChk_CQR = "";

            if (chk_PFI.Checked == true)
                sChk_PFI = "Y";
            else
                sChk_PFI = "";

            if (chk_AA.Checked == true)
                sChk_AA = "Y";
            else
                sChk_AA = "";

            if (chk_PPL.Checked == true)
                sChk_PPL = "Y";
            else
                sChk_PPL = "";

            if (chk_CLN.Checked == true)
                sChk_CLN = "Y";
            else
                sChk_CLN = "";

            if (chk_JCNET.Checked == true)
                sChk_JCNET = "Y";
            else
                sChk_JCNET = "";

            if (chk_Not_Send.Checked == true)
                sChk_Not_Send = "Y";
            else
                sChk_Not_Send = "";

            if (chk_Not_Used.Checked == true)
                sChk_Not_Used = "Y";
            else
                sChk_Not_Used = "";


            sPIC = txt_PIC.Text.Trim();
            sEMail = txt_EMail.Text.Trim();

            //===== 삭제
            sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body_Dest(sPTN_Name, sNation_ID, sDest_Code, sEMail, DefaultType);

            //===== 저장
            sResult = f_om_ptn_mail_body.save_PTN_Mail_Body_Dest(sPTN_Name, sNation_ID, sNation_Name, sDest_Code, sRep, sDest_Name, sFlogis_ID, sFlogis_Name,
                                         sChk_WCA, sChk_WPA, sChk_CQR, sChk_PFI, sChk_AA, sChk_PPL, sChk_CLN, sChk_JCNET, sChk_Not_Send, sChk_Not_Used, sPIC, sEMail, sGroup_Data, DefaultType);

            //===== 업데이트 (파트너 설정 데이터)
            sResult = f_om_ptn_mail_body.update_PTN_Mail_Body_Dest(sPTN_Name, sNation_ID, sDest_Code, sRep, sFlogis_ID, sFlogis_Name,
                                         sChk_WCA, sChk_WPA, sChk_CQR, sChk_PFI, sChk_AA, sChk_PPL, sChk_CLN, sChk_JCNET, sChk_Not_Send, sChk_Not_Used, sEMail, DefaultType);          

            txt_PIC.Text = ""; 
            txt_EMail.Text = "";
            
            cmd_Search_Click(null, null);

            txt_PIC.Focus();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }
        
        //===== 이메일 주소 체크
        public bool IsValidEmail(string email)
        {
            //bool valid = Regex.IsMatch(email, @"[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+(?:\.[a-zA-Z0-9!#$%&'*+/=?^_`{|}~-]+)*@(?:[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?\.)+[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?");
            //return valid;

            Regex regex = new Regex(@"^([0-9a-zA-Z]+)@([0-9a-zA-Z]+)(\.[0-9a-zA-Z]+){1,}$");             
 
            return regex.IsMatch(email);
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;
            string sPTN_Name, sNation_ID, sDest_Code, sEMail;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" || pop_Nation_ID.Text.Trim() == "" || txt_EMail.Text.Trim() == "")
            {
                XtraMessageBox.Show("삭제 조건이 충분하지 않습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();
            sNation_ID = pop_Nation_ID.Text.Trim();
            sDest_Code = pop_Dest_Code.Text.Trim();           
            sEMail = txt_EMail.Text.Trim();

            //=====
            sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body_Dest(sPTN_Name, sNation_ID, sDest_Code, sEMail, DefaultType);
         
            //=====
            txt_PIC.Text = "";
            txt_EMail.Text = "";
            
            cmd_Search_Click(null, null);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sSearch_Condition = "ALL";
            string sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail;
            string sDest_Code, sDest_Name, sFlogis_Code, sFlogis_Name, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sGroup_Data, sRep;
         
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

            if (sSearch_Condition == "ALL") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(DefaultType);
            if (sSearch_Condition == "Partner Name") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(txt_PTN_Name.Text.Trim(), DefaultType);
            if (sSearch_Condition == "Nation ID") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_Nation(pop_Nation_ID.Text.Trim(), DefaultType);
            if (sSearch_Condition == "Partner_Nation") dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(txt_PTN_Name.Text.Trim(), DefaultType);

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
                    sRep = dr_1["CHECK_REP"].ToString().Trim();

                    if (sRep != "")
                        sRep = "Y";
                    else
                        sRep = "";

                    if (sWCA != "Y" && sWPA != "Y" && sCQR != "Y" && sPFI != "Y" && sAA != "Y" && sPPL != "Y" && sCLN != "Y" && sJCNET != "Y")
                        sNone = "Y";
                    else
                        sNone = "";

                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();
                    sNot_Send = dr_1["NOT_SEND"].ToString().Trim();

                    sGroup_Data = dr_1["GROUP_DATA"].ToString().Trim();

                    sPIC = dr_1["PIC"].ToString().Trim();
                    sEMail = dr_1["EMAIL"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sPIC, sEMail, sDest_Code, sRep, sDest_Name, sFlogis_Code, sFlogis_Name, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send, sGroup_Data);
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


        
        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_PIC, string sArg_EMail,
                                          string sArg_Dest_Code, string sArg_Rep,   string sArg_Dest_Name, string sArg_Flogis_Code, string sArg_Flogis_Name, string sArg_WCA, 
                                          string sArg_WPA, string sArg_CQR, string sArg_PFI, string sArg_AA, string sArg_PPL, string sArg_CLN, string sArg_JCNET, string sArg_None,
                                          string sArg_Not_Used, string sArg_Not_Send, string sArg_Group_Data)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl.NewRow();

            dt_row["nation_id"] = sArg_Nation_ID;
            dt_row["nation_name"] = sArg_Nation_Name;
            dt_row["ptn_name"] = sArg_PTN_Name;

            dt_row["dest_code"] = sArg_Dest_Code;
            dt_row["sRepresent"] = sArg_Rep;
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
            dt_row["group_data"] = sArg_Group_Data;

            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_EMail;
            
            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
            //=====
            if (!(Common.comVarUserDEPT == "영업팀" || Common.comVarUserDEPT == "해외영업팀" || Common.comVarUserDEPT == "관리팀" || Common.comVarUserDEPT == "전산팀"))
            {
                XtraMessageBox.Show("권한이 없습니다. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cmd_Quit_Click(null, null);
                return;
            }

            //=====
            SqlDataReader dr_1 = null;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_Partner.Clear(); Application.DoEvents();
            grd_Partner_List.DataSource = null; Application.DoEvents();

            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Partner_Name(DefaultType);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    DataRow dt_row = null;
                    //=====
                    dt_row = _tbl_Partner.NewRow();                    
                    dt_row["ptn_name"] = dr_1["PTN_NAME"].ToString().Trim();
                    _tbl_Partner.Rows.Add(dt_row);
                }
            }
            dr_1.Close();

            grd_Partner_List.DataSource = _tbl_Partner;
            grd_Partner_List_View.RefreshData();
            grd_Partner_List.RefreshDataSource();
            grd_Partner_List_View.FocusedRowHandle = 0;

            grd_Partner_List.Location = new Point(145, 60);
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sPIC = "", sEMail = "";
            string sDest_Code, sDest_Name, sFlogis_Code, sFlogis_Name, sCheck_WCA, sCheck_WPA, sCheck_CQR, sCheck_PFI, sCheck_AA, sCheck_Not_Used, sCheck_Not_Send, sGroup_Data, sRep;
            string sCheck_PPL, sCheck_CLN, sCheck_JCNET;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();                        

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sNation_ID = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString();
                sNation_Name = grd_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString();

                sDest_Code = grd_List_View.GetRowCellValue(iRowHandle, "dest_code").ToString();
                sRep        = grd_List_View.GetRowCellValue(iRowHandle, "sRepresent").ToString();
                sDest_Name = grd_List_View.GetRowCellValue(iRowHandle, "dest_name").ToString();
                sFlogis_Code = grd_List_View.GetRowCellValue(iRowHandle, "flogis_code").ToString();
                sFlogis_Name = grd_List_View.GetRowCellValue(iRowHandle, "flogis_name").ToString();
                
                sCheck_WCA = grd_List_View.GetRowCellValue(iRowHandle, "check_wca").ToString();
                sCheck_WPA = grd_List_View.GetRowCellValue(iRowHandle, "check_wpa").ToString();
                sCheck_CQR = grd_List_View.GetRowCellValue(iRowHandle, "check_cqr").ToString();
                sCheck_PFI = grd_List_View.GetRowCellValue(iRowHandle, "check_pfi").ToString();
                sCheck_AA = grd_List_View.GetRowCellValue(iRowHandle, "check_aa").ToString();
                sCheck_PPL = grd_List_View.GetRowCellValue(iRowHandle, "check_ppl").ToString();
                sCheck_CLN = grd_List_View.GetRowCellValue(iRowHandle, "check_cln").ToString();
                sCheck_JCNET = grd_List_View.GetRowCellValue(iRowHandle, "check_jcnet").ToString();

                sCheck_Not_Used = grd_List_View.GetRowCellValue(iRowHandle, "not_used").ToString();
                sCheck_Not_Send = grd_List_View.GetRowCellValue(iRowHandle, "not_send").ToString();

                sGroup_Data = grd_List_View.GetRowCellValue(iRowHandle, "group_data").ToString();

                sPIC = grd_List_View.GetRowCellValue(iRowHandle, "pic").ToString();
                sEMail = grd_List_View.GetRowCellValue(iRowHandle, "email").ToString();

                txt_PTN_Name.Text = sPTN_Name;
                pop_Nation_ID.Text = sNation_ID;
                txt_Nation_Name.Text = sNation_Name;

                pop_Dest_Code.Text = sDest_Code;
                txt_Dest_Name.Text = sDest_Name;
                pop_Flogis_ID.Text = sFlogis_Code;
                txt_Flogis_Name.Text = sFlogis_Name;

                txt_Group_Data.Text = sGroup_Data;

                if (sRep == "Y")
                    chk_represent.Checked = true;
                else
                    chk_represent.Checked = false;


                if (sCheck_WCA == "Y")
                    chk_WCA.Checked = true;
                else
                    chk_WCA.Checked = false;

                if (sCheck_WPA == "Y")
                    chk_WPA.Checked = true;
                else
                    chk_WPA.Checked = false;

                if (sCheck_CQR == "Y")
                    chk_CQR.Checked = true;
                else
                    chk_CQR.Checked = false;

                if (sCheck_PFI == "Y")
                    chk_PFI.Checked = true;
                else
                    chk_PFI.Checked = false;

                if (sCheck_AA == "Y")
                    chk_AA.Checked = true;
                else
                    chk_AA.Checked = false;
                
                if (sCheck_PPL == "Y")
                    chk_PPL.Checked = true;
                else
                    chk_PPL.Checked = false;

                if (sCheck_CLN == "Y")
                    chk_CLN.Checked = true;
                else
                    chk_CLN.Checked = false;

                if (sCheck_JCNET == "Y")
                    chk_JCNET.Checked = true;
                else
                    chk_JCNET.Checked = false;
              
                if (sCheck_Not_Send == "Y")
                    chk_Not_Send.Checked = true;
                else
                    chk_Not_Send.Checked = false;

                if (sCheck_Not_Used == "Y")
                    chk_Not_Used.Checked = true;
                else
                    chk_Not_Used.Checked = false;             

                txt_PIC.Text = sPIC;
                txt_EMail.Text = sEMail;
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
                    case "[ PARTNER CODE ]": { search_Code_Grid_View("CUST_ID LIKE", "CUST_ENAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    case "[ DEST CODE ]": { search_Code_Grid_View("PORT_ID LIKE", "PORT_NAME LIKE", "", "", txt_DESC.Text.Trim(), "TWO"); break; }
                    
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
                case "[ PARTNER CODE ]": { pop_Flogis_ID.Text = sCode; break; }
                case "[ DEST CODE ]": { pop_Dest_Code.Text = sCode; break; }
                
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

        private void pop_Flogis_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Flogis_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Flogis_ID_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Flogis_ID.Text.Trim() == "")
            {
                txt_Flogis_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_customer.get_Customer_1(pop_Flogis_ID.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Flogis_Name.Text = dr_1["CUST_ENAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Flogis_ID.Text = "";
                txt_Flogis_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Flogis_ID_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_customer.get_Customer_Liner("P");

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_ename";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ PARTNER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void pop_Dest_Code_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Dest_Code.Properties.PopupControl = pop_Help1;
        }

        private void pop_Dest_Code_Leave(object sender, EventArgs e)
        {
            //=====
            if (pop_Dest_Code.Text.Trim() == "")
            {
                txt_Dest_Name.Text = "";
                return;
            }

            //=====
            SqlDataReader dr_1;

            dr_1 = f_co_air_port.get_AIR_Port_1(pop_Dest_Code.Text.Trim());
            if (dr_1.HasRows)
            {
                dr_1.Read();
                txt_Dest_Name.Text = dr_1["PORT_NAME"].ToString().Trim();
            }
            else
            {
                XtraMessageBox.Show("Port Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                pop_Dest_Code.Text = "";
                txt_Dest_Name.Text = "";
            }
            dr_1.Close();
        }

        private void pop_Dest_Code_Popup(object sender, EventArgs e)
        {
            //=====
            dt_POPUP = f_co_air_port.get_AIR_Port();

            grd_Help1_View.Columns[0].FieldName = "port_id";
            grd_Help1_View.Columns[1].FieldName = "port_name";
            grd_Help1.DataSource = dt_POPUP;

            lbl_Title.Text = "[ DEST CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            //=====
            _tbl.Clear();

            txt_PTN_Name.Text = "";
            pop_Nation_ID.Text = ""; 
            txt_Nation_Name.Text = "";           
            pop_Dest_Code.Text = "";
            txt_Dest_Name.Text = "";
            pop_Flogis_ID.Text = "";
            txt_Flogis_Name.Text = "";

            chk_WCA.Checked = false;
            chk_WPA.Checked = false;
            chk_CQR.Checked = false;
            chk_PFI.Checked = false;
            chk_AA.Checked = false;
            chk_PPL.Checked = false;
            chk_CLN.Checked = false;
            chk_JCNET.Checked = false;
            chk_Not_Send.Checked = false;
            chk_Not_Used.Checked = false;

            txt_PIC.Text = ""; 
            txt_EMail.Text = "";

            Application.DoEvents();
        }

  
        private void txt_PTN_Name_KeyDown(object sender, KeyEventArgs e)
        {
            grd_Partner_List_View.Columns["ptn_name"].FilterInfo = new DevExpress.XtraGrid.Columns.ColumnFilterInfo("[ptn_name] LIKE '%" + txt_PTN_Name.Text + "%'");
        }

        private void txt_PTN_Name_EditValueChanged(object sender, EventArgs e)
        {            
            if (this.ActiveControl.Parent.Name == "txt_PTN_Name") //===== 현재 포커스가 txt_PTN_Name.Text 일때만 체크
            {
                if (txt_PTN_Name.Text != "")
                {
                    grd_Partner_List_View.Columns["ptn_name"].FilterInfo = new DevExpress.XtraGrid.Columns.ColumnFilterInfo("[ptn_name] LIKE '%" + txt_PTN_Name.Text + "%'");
                    grd_Partner_List.Visible = true;                    
                }
                else
                {
                    grd_Partner_List.Visible = false;                    
                }
            }
        }

    

        private void txt_PTN_Name_KeyDown_1(object sender, KeyEventArgs e)
        {
            //=====            
            if (e.KeyCode == Keys.Enter)
            {
                if (grd_Partner_List.Visible == true)
                    grd_Partner_List.Visible = false;
                else
                    cmd_Search_Click(null, null);
            }
            else if(e.KeyCode == Keys.Down)
            {
                grd_Partner_List.Focus();
            }
        }

        private void grd_Partner_List_View_DoubleClick(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;

            iRowHandle = grd_Partner_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                txt_PTN_Name.Text = grd_Partner_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                grd_Partner_List.Visible = false;              
            }
        }

        private void grd_Partner_List_KeyDown(object sender, KeyEventArgs e)
        {
            int iRowHandle;

            iRowHandle = grd_Partner_List_View.FocusedRowHandle;

            if (iRowHandle == 0)
            {
                if (e.KeyCode == Keys.Up)
                {
                    txt_PTN_Name.Focus();
                }
            }
        }

        private void grd_Partner_List_View_KeyDown(object sender, KeyEventArgs e)
        {
            int iRowHandle;

            iRowHandle = grd_Partner_List_View.FocusedRowHandle;

            if (e.KeyCode == Keys.Enter)
            {
                txt_PTN_Name.Text = grd_Partner_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                txt_PTN_Name.Focus();
                grd_Partner_List.Visible = false;           
            }
        }

        private void cmd_Excel_Click(object sender, EventArgs e)
        {
            //=====
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "*.xlsx|*.xlsx";
            dlg.FileName = "Mail Ptn " + DateTime.Now.ToString("_yyyymmdd_hhmmss");
            if (dlg.ShowDialog() == DialogResult.OK)
            {

                grd_List.ExportToXlsx(dlg.FileName);
                VerifyFileProduced(dlg.FileName, "Excel");
            }
        }
  

        private void VerifyFileProduced(string fileName, string TypeFile)
        {
            //=====
            FileInfo fileInfo = new FileInfo(fileName);
            if (fileInfo.Exists)
            {
                MessageBox.Show("Excel File completed...! ", "Data Saved", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Data Not Saved", "File Not Saved", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Form1_DragDrop(object sender, DragEventArgs e)
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);

            try
            {
             
                foreach (string file in files)
                {
                    Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                    grd_List.DataSource = null;
                    grd_List.DataSource = ExcelRead_PTN_HEAD(file, _tbl);
                    
                    Cursor.Current = Cursors.Default; Application.DoEvents();
                }
            }
            catch (Exception ee)
            {
                Console.WriteLine("예외가 발생한 곳(line): {0}", ee.StackTrace);

                DevExpress.XtraEditors.XtraMessageBox.Show("Excel err....!", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);

            }

        }

        private object ExcelRead_PTN_HEAD(string strFilePath, DataTable _tbl_MAIL)
        {
             //===== 엑셀 문서 내용 추출
            IWorkbook workbook = null;
            ISheet sheet = null;
            string value = "";
            //string[,] GridARR;

            DataRow dt_row = null;


            try
            {
                using (FileStream fileStream = new FileStream(strFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    string extension = Path.GetExtension(strFilePath);

                    if (extension == ".xls" || extension == ".XLS")
                    {
                        workbook = new HSSFWorkbook(fileStream);
                    }
                    else if (extension == ".xlsx" || extension == ".XLSX")
                    {
                        workbook = new NPOI.XSSF.UserModel.XSSFWorkbook(fileStream);
                    }
                    else
                    {
                        XtraMessageBox.Show("Only Excel files can be selected ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    }

                    string headerName = "";
                    int startRow = 0;
                    int indexcode = -1;


                    if (!string.IsNullOrEmpty(strFilePath))
                    {

                        sheet = workbook.GetSheetAt(0);

                        _tbl_MAIL.Clear();
                        // A 헤더에 해당하는 열의 인덱스 찾기
                        for (int row = 0; row <= 100; row++)
                        {
                            for (int col = 0; col <= 100; col++)
                            {
                                headerName = "";
                                IRow currentRow = sheet.GetRow(row);
                                // 공백 행인지 확인하고, 공백 행이라면 처리를 건너뜁니다.
                              
                                if (currentRow != null)
                                {
                                    ICell cell = sheet.GetRow(row).GetCell(col);
                                    if (cell != null && cell.CellType == CellType.String)
                                    {
                                        headerName = cell.StringCellValue.ToString().ToUpper().Trim();
                                        if (headerName.ToUpper().Trim() == "NATION") indexcode = col;
                                        startRow = row;
                                    }
                                }
                            }
                            if (indexcode > -1) break;
                        }


                        //=====
                        if (!string.IsNullOrEmpty(strFilePath))
                        {
                            //===== Sheet 존재 여부 체크        
                            sheet = workbook.GetSheetAt(0);


                            //===== 2번째 행까지 제목. 3번째 행부터 데이터 시작하는 경우 row=2.
                            for (int row = startRow + 1; row <= sheet.LastRowNum; row++)
                            {
                                if (sheet.GetRow(row) == null) continue;
                                //if (sheet.GetRow(row).GetCell(0) == null) continue;
                                dt_row = _tbl_MAIL.NewRow();
                                for (int col = 0; col <= sheet.GetRow(row).LastCellNum - 1; col++)
                                {
                                    value = "";
                                    if (sheet.GetRow(row) != null)
                                    {
                                        ICell cell = sheet.GetRow(row).GetCell(col);

                                        if (cell != null)
                                        {

                                            switch (cell.CellType)
                                            {
                                                case CellType.String:
                                                    value = cell.StringCellValue.ToUpper().Trim();
                                                    break;
                                                case CellType.Numeric:

                                                    DataFormatter dataFormatter;
                                                    if (DateUtil.IsCellDateFormatted(cell))
                                                    {
                                                        value = cell.DateCellValue.ToString("yyyy-MM-dd").Replace("'", ""); ;
                                                    }
                                                    else
                                                    {
                                                        value = cell.NumericCellValue.ToString(CultureInfo.InvariantCulture);
                                                    }
                                                    break;


                                                case CellType.Formula:
                                                    switch (cell.CachedFormulaResultType)
                                                    {
                                                        case CellType.String:
                                                            value = cell.StringCellValue.ToUpper().Trim();
                                                            break;
                                                        case CellType.Numeric:
                                                            //excel trigger is probably out-of-date
                                                            value = (cell.CellFormula == "TODAY()" ? DateTime.Today.ToOADate() : cell.NumericCellValue).ToString().Trim();
                                                            break;
                                                        case CellType.Error:
                                                            value = "#N/A";
                                                            break;
                                                    }
                                                    break;

                                                case CellType.Boolean:
                                                    value = cell.BooleanCellValue.ToString().Trim();
                                                    break;

                                                case CellType.Error:
                                                    value = "#N/A";
                                                    break;

                                                default:
                                                    value = cell.StringCellValue.ToUpper().Trim();
                                                    break;
                                            }//end switch
                                        }
                                    }


                                
                               
                                    if (col == indexcode)
                                    {
                                        dt_row["nation_name"] = value.ToString().Trim();
                                         SqlDataReader dr_1 = null;

                                         dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_NationID(dt_row["nation_name"].ToString().Trim().ToUpper().Replace(" ",""));

                                        if (dr_1.HasRows)
                                        {
                                            dr_1.Read();
                                            dt_row["nation_id"] = dr_1["nation_id"].ToString();
                                        }
                                        dr_1.Close();
                                    }
                                    else if (col == indexcode + 1)
                                    {
                                        dt_row["ptn_name"] = value.ToString().Trim().Replace("'", "").Replace("\"", "");
                                    }
                                    else if (col == indexcode + 2)
                                    {
                                        dt_row["sRepresent"] = value.ToString().Trim().Replace("'", "");
                                    }
                                    else if (col == indexcode + 3)
                                    {
                                        dt_row["pic"] = value.ToString().Trim().Replace("'", "");
                                    }
                                    else if (col == indexcode + 4)
                                    {
                                        dt_row["email"] = value.ToString().Trim().Replace("'", "");
                                    }
                                    else if (col == indexcode + 5)
                                    {
                                        dt_row["check_jcnet"] = value.ToString().Trim().Replace("'", "");
                                    }
                                    else if (col == indexcode + 6)
                                    {
                                        dt_row["check_wca"] = value.ToString().Trim().Replace("'", "");
                                    }


                                }

                                if (dt_row["nation_id"] == null && dt_row["nation_name"] == null && (dt_row["sRepresent"] == null || dt_row["pic"] == null))
                                {
                                    break;
                                }



                                if (dt_row["email"].ToString().Trim() != "")
                                {

                                    //===== 저장
                                    string sResult = f_om_ptn_mail_body.save_PTN_Mail_Body_Dest(dt_row["ptn_name"].ToString(), dt_row["nation_id"].ToString(), dt_row["nation_name"].ToString(), "", dt_row["sRepresent"].ToString(), "",
                                        "", "", dt_row["check_wca"].ToString(), "", "", "", "", "", "", dt_row["check_jcnet"].ToString(), "", "", dt_row["pic"].ToString(), dt_row["email"].ToString(), "", DefaultType);
                                   // SqlDataReader dr_1 = null;
                                   // dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body_CHK(dt_row["email"].ToString().Trim().ToUpper().Replace(" ", ""));
                                   //
                                   // if (dr_1.HasRows)
                                   // {
                                   //     dr_1.Read();
                                   //     dt_row["nation_id"] = dr_1["nation_id"].ToString();
                                   // }
                                   // else
                                   // {
                                   //     //===== 저장
                                   //     string sResult = f_om_ptn_mail_body.save_PTN_Mail_Body_Dest(dt_row["ptn_name"].ToString(), dt_row["nation_id"].ToString(), dt_row["nation_name"].ToString(), "", dt_row["sRepresent"].ToString(), "",
                                   //         "", "", dt_row["check_wca"].ToString(), "", "", "", "", "", "", dt_row["check_jcnet"].ToString(), "", "", dt_row["pic"].ToString(), dt_row["email"].ToString(), "", DefaultType);
                                   //
                                   // }
                                   // dr_1.Close();
                                 
                                }


                            }
                        }
                    }//using
                    return _tbl_MAIL;
                }
            }
            catch (OutOfMemoryException ex)
            {
                MessageBox.Show("The Excel file is too large to process due to insufficient system memory.\nPlease split the file and upload it again.", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
            catch (Exception e)
            {
                Console.WriteLine("예외가 발생한 곳(line): {0}", e.StackTrace);
                XtraMessageBox.Show("Problem occurs when uploading Excel...!\0\0\0\0\0" + "\n\r" + e.Message.ToString() + "   ", "[ ERR ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return null;
            }
        }


        private void Form1_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
        }

        
    }
}