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
    public partial class frmPTN_Group_MNG : DevExpress.XtraEditors.XtraForm
    {
        //=====        
        DataTable _tbl = new DataTable();
        DataTable _tbl_GroupID = new DataTable();
        DataTable _tbl_GroupMail = new DataTable();
        string DefaultType = "1";
       
        public frmPTN_Group_MNG()
        {
            InitializeComponent();

            //===== 초기화
            CreateTable();
            CreateTable_Group_ID();
            CreateTable_Group_Mail();

            if (Common.comVarUserDEPT == "영업팀")
            {
                DefaultType = "2";
            }
            else if (Common.comVarUserDEPT == "해외영업팀")
            {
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
            _tbl.Columns.Add("rep", typeof(string));
            _tbl.Columns.Add("pic", typeof(string));
            _tbl.Columns.Add("email", typeof(string));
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
        }

        private void CreateTable_Group_ID()
        {
            //=====
            _tbl_GroupID.Columns.Add("seq", typeof(string));
            _tbl_GroupID.Columns.Add("group_mail_id", typeof(string));
            _tbl_GroupID.Columns.Add("group_mail_name", typeof(string));
            _tbl_GroupID.Columns.Add("w_id", typeof(string));            
        }

        private void CreateTable_Group_Mail()
        {
            //=====
            _tbl_GroupMail.Columns.Add("seq", typeof(string));
            _tbl_GroupMail.Columns.Add("ptn_name", typeof(string));
            _tbl_GroupMail.Columns.Add("ptn_rep", typeof(string));
            _tbl_GroupMail.Columns.Add("pic", typeof(string));
            _tbl_GroupMail.Columns.Add("email", typeof(string));
            _tbl_GroupMail.Columns.Add("not_used", typeof(string));
            _tbl_GroupMail.Columns.Add("not_send", typeof(string));
        }

        private void frmPTN_Group_MNG_Load(object sender, EventArgs e)
        {
            grd_List_Group.DataSource = _tbl_GroupID;
            grd_List_GroupMail.DataSource = _tbl_GroupMail;

            cmd_Search_Click(null, null);
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====            
            string sNation_ID, sNation_Name, sPTN_Name, sRep, sPIC, sEMail, sDest_Code, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            _tbl.Clear();           
            _tbl_GroupID.Clear();
            _tbl_GroupMail.Clear();            

            Application.DoEvents();

            grd_List.DataSource = null;
            grd_List_Group.DataSource = null;
            grd_List_GroupMail.DataSource = null; 

            Application.DoEvents();          

            //=====
            SqlDataReader dr_1 = null;

            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(DefaultType);           
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sNation_ID   = dr_1["NATION_ID"].ToString().Trim();
                    sNation_Name = dr_1["NATION_NAME"].ToString().Trim();
                    sPTN_Name    = dr_1["PTN_NAME"].ToString().Trim();
                    sDest_Code   = dr_1["DEST_CODE"].ToString().Trim();
                    sRep         = dr_1["CHECK_REP"].ToString().Trim();
                    sPIC         = dr_1["PIC"].ToString().Trim();
                    sEMail       = dr_1["EMAIL"].ToString().Trim();

                    sWCA         = dr_1["CHECK_WCA"].ToString().Trim();
                    sWPA         = dr_1["CHECK_WPA"].ToString().Trim();
                    sCQR         = dr_1["CHECK_CQR"].ToString().Trim();
                    sPFI         = dr_1["CHECK_PFI"].ToString().Trim();
                    sAA          = dr_1["CHECK_AA"].ToString().Trim();
                    sPPL         = dr_1["CHECK_PPL"].ToString().Trim();
                    sCLN         = dr_1["CHECK_CLN"].ToString().Trim();
                    sJCNET       = dr_1["CHECK_JCNET"].ToString().Trim();

                    if (sWCA != "Y" && sWPA != "Y" && sCQR != "Y" && sPFI != "Y" && sAA != "Y" && sPPL != "Y" && sCLN != "Y" && sJCNET != "Y")
                        sNone = "Y";
                    else
                        sNone = "";

                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();
                    sNot_Send = dr_1["NOT_SEND"].ToString().Trim();

                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sDest_Code, sRep, sPIC, sEMail, sWCA, sWPA, sCQR, sPFI, sAA, sPPL, sCLN, sJCNET, sNone, sNot_Used, sNot_Send);
                }
            }
            dr_1.Close();
            grd_List.DataSource = _tbl;
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

            //===== 입력창 초기화
            cmd_New_Click(null, null);

            //===== Group ID 정보 가져오기
            Group_Mail_Search();

            //===== Group에 해당하는 메일 주소 가져오기
            grd_List_Group_View_Click(null, null);
        }

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_Dest_Code, string sArg_REP, string sArg_PIC, string sArg_EMail,
                                          string sArg_WCA, string sArg_WPA, string sArg_CQR, string sArg_PFI, string sArg_AA, string sArg_PPL, string sArg_CLN, string sArg_JCNET, string sArg_None, 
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
            dt_row["rep"] = sArg_REP;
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
            dt_row["not_used"] = sArg_Not_Used;
            dt_row["not_send"] = sArg_Not_Send;

            _tbl.Rows.Add(dt_row);
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sSearch_SN = "", sNew_Group_ID = "", sTemp_No = "", sResult, sGroup_Mail_ID;
            int iTemp_No;
            int iRowHandle;

            //=====
            SqlDataReader dr_1 = null;

            if (txt_Group_Name.Text.Trim()=="")
            {
                XtraMessageBox.Show("You have to Insert Group Name...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

           
            //===== 신규 Group ID 생성
            sSearch_SN = "PMG" + DateTime.Today.ToString("yyyyMMdd");
            dr_1 = f_om_ptn_mail_group.get_PTN_Mail_Group_ID(sSearch_SN);
            if (dr_1.HasRows)
            {
                dr_1.Read();              
                //=====
                sTemp_No = dr_1["group_mail_id"].ToString().Trim().Substring(dr_1["group_mail_id"].ToString().Trim().Length-3,3);
                iTemp_No = int.Parse(sTemp_No) + 1;
                if(iTemp_No>99)
                {
                    sTemp_No = iTemp_No.ToString();
                }else if (iTemp_No>9)
                {
                    sTemp_No = "0" + iTemp_No.ToString();
                }
                else
                {
                    sTemp_No = "00" + iTemp_No.ToString();
                }

                sNew_Group_ID = "PMG" + DateTime.Today.ToString("yyyyMMdd") + sTemp_No;
                
            }
            else
            {
                sNew_Group_ID = "PMG" + DateTime.Today.ToString("yyyyMMdd") + "001";
            }


            //=====
            sResult = f_om_ptn_mail_group.save_PTN_Mail_Group(sNew_Group_ID, txt_Group_Name.Text.Trim(), DefaultType);

            //===== 입력창 초기화
            cmd_New_Click(null, null);

            //===== Group ID 정보 가져오기
            Group_Mail_Search();

            //===== 저장된 Group으로 포커스 이동
            for (int i = 0; i <= grd_List_Group_View.DataRowCount - 1; i++)
            {
                sGroup_Mail_ID = grd_List_Group_View.GetRowCellValue(i, "group_mail_id").ToString().Trim();
                if (sGroup_Mail_ID == sNew_Group_ID)
                {
                    iRowHandle = i;                    
                    grd_List_Group_View.FocusedRowHandle = iRowHandle;
                }
            }

            //===== Group에 해당하는 메일 주소 가져오기
            grd_List_Group_View_Click(null, null);


        }

        private void Group_Mail_Search()
        {
            //=====            
            string sGroup_Mail_ID, sGroup_Mail_Name, sW_ID, sSeq;
            int iSEQ;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            _tbl_GroupID.Clear(); Application.DoEvents();
            grd_List_Group.DataSource = null; Application.DoEvents();

            //=====
            SqlDataReader dr_1 = null;
            iSEQ = 1;
            dr_1 = f_om_ptn_mail_group.get_PTN_Mail_Group_Data(Common.comVarUserID, DefaultType);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sSeq = (iSEQ++).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    sGroup_Mail_ID = dr_1["GROUP_MAIL_ID"].ToString().Trim();
                    sGroup_Mail_Name = dr_1["GROUP_MAIL_NAME"].ToString().Trim();
                    sW_ID = dr_1["W_ID"].ToString().Trim();
                  

                    //=====
                    Group_Display_DataSet(sSeq, sGroup_Mail_ID, sGroup_Mail_Name, sW_ID);
                }
            }
            dr_1.Close();
            grd_List_Group.DataSource = _tbl_GroupID;
            grd_List_Group_View.RefreshData();
            grd_List_Group.RefreshDataSource();
            grd_List_Group_View.FocusedRowHandle = 0;

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();

        }

        private void Group_Display_DataSet(string sArg_SEQ, string sArg_Group_Mail_ID, string sArg_Group_Mail_Name, string sArg_W_ID)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_GroupID.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["group_mail_id"] = sArg_Group_Mail_ID;
            dt_row["group_mail_name"] = sArg_Group_Mail_Name;
            dt_row["w_id"] = sArg_W_ID;
           
            _tbl_GroupID.Rows.Add(dt_row);
        }

        private void grd_List_Group_View_Click(object sender, EventArgs e)
        {
            int iRowHandle, iSEQ;
            string sPtn_Name, sNation_ID, sPIC, sRep, sEmail, sNot_Used, sNot_Send;
            string sSeq, sW_ID;

             //=====
            iRowHandle = grd_List_Group_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====               
                txt_Group_Name.Properties.ReadOnly = true;

                txt_Group_Name.Properties.Appearance.BackColor = Color.FromArgb(235, 236, 239);

                txt_Group_Name.Text = grd_List_Group_View.GetRowCellValue(iRowHandle, "group_mail_name").ToString();

                txt_Group_ID.Text = grd_List_Group_View.GetRowCellValue(iRowHandle, "group_mail_id").ToString();

                sW_ID = grd_List_Group_View.GetRowCellValue(iRowHandle, "w_id").ToString();

                if (Common.comVarUserID == sW_ID)
                {
                    cmd_Delete.Enabled = true;
                    cmd_Email_Apply.Enabled = true;
                    cmd_Left.Enabled = true;
                    cmd_Right.Enabled = true;
                }
                else
                {
                    cmd_Delete.Enabled = false;
                    cmd_Email_Apply.Enabled = false;
                    cmd_Left.Enabled = false;
                    cmd_Right.Enabled = false;
                }

                cmd_Save.Enabled = false;
                


                //===== Group ID에 해당하는 메일 주소 가져오기                
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                _tbl_GroupMail.Clear(); Application.DoEvents();
                grd_List_GroupMail.DataSource = null; Application.DoEvents();
                
                //=====
                SqlDataReader dr_1 = null;
                iSEQ = 1;
                dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(txt_Group_ID.Text.Trim(), DefaultType);
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (iSEQ++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");

                        sPtn_Name = dr_1["ptn_name"].ToString().Trim();
                        sRep      = dr_1["check_rep"].ToString().Trim();
                        sPIC      = dr_1["pic"].ToString().Trim();
                        sEmail    = dr_1["email"].ToString().Trim();
                        sNot_Used = dr_1["not_used"].ToString().Trim();
                        sNot_Send = dr_1["not_send"].ToString().Trim();


                        //=====
                        Group_Mail_Display_DataSet(sSeq, sPtn_Name, sRep, sPIC, sEmail, sNot_Used, sNot_Send);
                    }
                }
                dr_1.Close();
                grd_List_GroupMail.DataSource = _tbl_GroupMail;
                grd_List_GroupMail_View.RefreshData();
                grd_List_GroupMail.RefreshDataSource();
                grd_List_GroupMail_View.FocusedRowHandle = 0;

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }

        }

        private void Group_Mail_Display_DataSet(string sArg_SEQ, string sArg_Ptn_Name, string sRep, string sArg_PIC, string sArg_Email, string sArg_Not_Used, string sArg_Not_Send)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_GroupMail.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["ptn_name"] = sArg_Ptn_Name;
            dt_row["ptn_rep"] = sRep;
            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_Email;
            dt_row["not_used"] = sArg_Not_Used;
            dt_row["not_send"] = sArg_Not_Send;

            _tbl_GroupMail.Rows.Add(dt_row);
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            txt_Group_Name.Properties.ReadOnly = false;
            txt_Group_Name.Properties.Appearance.BackColor = Color.White; ;
            txt_Group_Name.Text = "";
            txt_Group_ID.Text = "";
            cmd_Save.Enabled = true;
            cmd_Delete.Enabled = false;
        }

        private void cmd_Left_Click(object sender, EventArgs e)
        {
            int iRowHandle, iHandle;
            string sField_Name, sEmail, sNation_id, sNation_Name, sPtn_Name, sRep, sPIC, sSeq, sNot_Used, sNot_Send;

            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;
            if (txt_Group_ID.Text == "" )
            {
                XtraMessageBox.Show("Please select a Group Name....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
     

            if (iRowHandle >= 0)
            {
                if (sField_Name == "email")
                {
                    sEmail = grd_List_View.GetRowCellValue(iRowHandle, "email").ToString().Trim();
                    sNation_id = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString().Trim();
                    sRep = grd_List_View.GetRowCellValue(iRowHandle, "rep").ToString().Trim();
                    sPIC = grd_List_View.GetRowCellValue(iRowHandle, "pic").ToString().Trim();
                    sPtn_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString().Trim();
                    sNot_Used = grd_List_View.GetRowCellValue(iRowHandle, "not_used").ToString().Trim();
                    sNot_Send = grd_List_View.GetRowCellValue(iRowHandle, "not_send").ToString().Trim();

                    //==== 이미 등록되어 있는 이메일인지 체크                   
                    for (int i = 0; i <= grd_List_GroupMail_View.DataRowCount - 1; i++)
                    {
                        if (sEmail == grd_List_GroupMail_View.GetRowCellValue(i, "email").ToString().Trim())
                        {
                            XtraMessageBox.Show("This email is already registered....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            return;
                        }
                    }

                    grd_List_GroupMail_View.AddNewRow();
                    iHandle = grd_List_GroupMail_View.GetRowHandle(grd_List_GroupMail_View.DataRowCount);

                    //=====
                    if (grd_List_GroupMail_View.IsNewItemRow(iHandle))
                    {
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["nation_id"], sNation_id);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["ptn_name"], sPtn_Name);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["ptn_rep"], sRep);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["pic"], sPIC);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["email"], sEmail);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["not_used"], sNot_Used);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["not_send"], sNot_Send);
                    }

                    grd_List_GroupMail_View.RefreshData();
                    Application.DoEvents();

                  
                }
                else if (sField_Name == "ptn_name")
                {
                    sPtn_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString().Trim();

                    for (int i = 0; i < grd_List_View.RowCount; i++)
                    {
                        int visibleRowHandle = grd_List_View.GetVisibleRowHandle(i);

                        if (visibleRowHandle < 0)
                            continue;

                        string rowPtnName = grd_List_View.GetRowCellValue(visibleRowHandle, "ptn_name").ToString().Trim();
                        if (rowPtnName != sPtn_Name)
                            continue;

                        string email = grd_List_View.GetRowCellValue(visibleRowHandle, "email").ToString().Trim();
                        if (email == "")
                            continue;

                        //==== 이미 등록되어 있는 이메일인지 체크
                        bool isDuplicate = false;
                        for (int j = 0; j < grd_List_GroupMail_View.DataRowCount; j++)
                        {
                            object existingEmailObj = grd_List_GroupMail_View.GetRowCellValue(j, "email");
                            string existingEmail = (existingEmailObj == null) ? "" : existingEmailObj.ToString().Trim();
                            if (email == existingEmail)
                            {
                                isDuplicate = true;
                                break;
                            }
                        }

                        if (isDuplicate)
                            continue;

                        grd_List_GroupMail_View.AddNewRow();
                        iHandle = grd_List_GroupMail_View.GetRowHandle(grd_List_GroupMail_View.DataRowCount);

                        if (grd_List_GroupMail_View.IsNewItemRow(iHandle))
                        {
                            string nationIdObj = grd_List_View.GetRowCellValue(visibleRowHandle, "nation_id").ToString().Trim();
                            string ptnNameObj  = grd_List_View.GetRowCellValue(visibleRowHandle, "ptn_name").ToString().Trim();
                            string ptnRepObj   = grd_List_View.GetRowCellValue(visibleRowHandle, "rep").ToString().Trim();
                            string picObj      = grd_List_View.GetRowCellValue(visibleRowHandle, "pic").ToString().Trim();

                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "nation_id", (nationIdObj == null) ? "" : nationIdObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "ptn_name",  (ptnNameObj == null)  ? "" : ptnNameObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "ptn_rep",   (ptnRepObj == null)   ? "" : ptnRepObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "pic",       (picObj == null)      ? "" : picObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "email",     email);
                        }

                        grd_List_GroupMail_View.RefreshData();
                    }

                }
                else if (sField_Name == "nation_name")
                {
                    SqlDataReader dr_1 = null;
                    sNation_Name = grd_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString().Trim();

                    for (int i = 0; i < grd_List_View.RowCount; i++)
                    {
                        int visibleRowHandle = grd_List_View.GetVisibleRowHandle(i);

                        if (visibleRowHandle < 0)
                            continue;

                        string rowPtnName = grd_List_View.GetRowCellValue(visibleRowHandle, "nation_name").ToString().Trim();
                        if (rowPtnName != sNation_Name)
                            continue;

                        string email = grd_List_View.GetRowCellValue(visibleRowHandle, "email").ToString().Trim();
                        if (email == "")
                            continue;

                        //==== 이미 등록되어 있는 이메일인지 체크
                        bool isDuplicate = false;
                        for (int j = 0; j < grd_List_GroupMail_View.DataRowCount; j++)
                        {
                            object existingEmailObj = grd_List_GroupMail_View.GetRowCellValue(j, "email");
                            string existingEmail = (existingEmailObj == null) ? "" : existingEmailObj.ToString().Trim();
                            if (email == existingEmail)
                            {
                                isDuplicate = true;
                                break;
                            }
                        }

                        if (isDuplicate)
                            continue;

                        grd_List_GroupMail_View.AddNewRow();
                        iHandle = grd_List_GroupMail_View.GetRowHandle(grd_List_GroupMail_View.DataRowCount);

                        if (grd_List_GroupMail_View.IsNewItemRow(iHandle))
                        {
                            string nationIdObj = grd_List_View.GetRowCellValue(visibleRowHandle, "nation_id").ToString().Trim();
                            string ptnNameObj  = grd_List_View.GetRowCellValue(visibleRowHandle, "ptn_name").ToString().Trim();
                            string ptnRepObj   = grd_List_View.GetRowCellValue(visibleRowHandle, "rep").ToString().Trim();
                            string picObj      = grd_List_View.GetRowCellValue(visibleRowHandle, "pic").ToString().Trim();

                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "nation_id", (nationIdObj == null) ? "" : nationIdObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "ptn_name",  (ptnNameObj == null)  ? "" : ptnNameObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "ptn_rep",   (ptnRepObj == null)   ? "" : ptnRepObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "pic",       (picObj == null)      ? "" : picObj.ToString().Trim());
                            grd_List_GroupMail_View.SetRowCellValue(iHandle, "email",     email);
                        }

                        grd_List_GroupMail_View.RefreshData();
                    }
                }
            }
        }
       
        private void cmd_Right_Click(object sender, EventArgs e)
        {
            int iRowHandle, iHandle;
            string sSeq;

            iRowHandle = grd_List_GroupMail_View.FocusedRowHandle;          

            if (txt_Group_ID.Text == "")
            {
                XtraMessageBox.Show("Please select a Group Name....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (iRowHandle >= 0)
            {
                grd_List_GroupMail_View.DeleteRow(iRowHandle);

                grd_List_GroupMail_View.RefreshData();
                Application.DoEvents();

                for (int i = 0; i < grd_List_GroupMail_View.DataRowCount; i++)
                {
                    sSeq = (i + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    iHandle = grd_List_GroupMail_View.GetRowHandle(i);
                    grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["seq"], sSeq);
                }

                grd_List_GroupMail_View.RefreshData();
                Application.DoEvents();
            }
            else
            {
                XtraMessageBox.Show("Please select an Email Address...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
        }

        private void cmd_Email_Apply_Click(object sender, EventArgs e)
        {
            //=====
            string sPtn_Name, sPic_Name, sEmail, sGroup_Data, sResult;

            DialogResult sYesNo = XtraMessageBox.Show("Do you want to apply email to the group...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            SqlDataReader dr_1 = null;

            //===== Group Data 초기화 - 모두 지움      
            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(txt_Group_ID.Text.Trim(), DefaultType);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                                  
                    sPtn_Name   = dr_1["PTN_NAME"].ToString().Trim();
                    sPic_Name   = dr_1["pic"].ToString().Trim();          
                    sEmail      = dr_1["EMAIL"].ToString().Trim();
                    sGroup_Data = dr_1["GROUP_DATA"].ToString().Trim().Replace(txt_Group_ID.Text.Trim(),"");
                    sResult = f_om_ptn_mail_body.update_PTN_Group_Main(sPtn_Name, sPic_Name, sEmail, sGroup_Data);
                }
            }
            dr_1.Close();

            //===== Group Data 새로 생성
            for (int i = 0; i <= grd_List_GroupMail_View.DataRowCount - 1; i++)
            {
                sPtn_Name = grd_List_GroupMail_View.GetRowCellValue(i, "ptn_name").ToString().Trim();
                sEmail    = grd_List_GroupMail_View.GetRowCellValue(i, "email").ToString().Trim();
                dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(sPtn_Name, sEmail, DefaultType);              
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {

                        sPtn_Name   = dr_1["PTN_NAME"].ToString().Trim();
                        sPic_Name   = dr_1["pic"].ToString().Trim();              
                        sEmail      = dr_1["EMAIL"].ToString().Trim();
                        sGroup_Data = dr_1["GROUP_DATA"].ToString().Trim() + txt_Group_ID.Text.Trim(); //===== 그룹 데이터 추가
                        sResult = f_om_ptn_mail_body.update_PTN_Group_Main(sPtn_Name, sPic_Name, sEmail, sGroup_Data);
                    }
                }
                dr_1.Close();
            }

            //===== 저장한 자료 다시 로드하기
            grd_List_Group_View_Click(null, null);



        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            string sResult;
            string sPtn_Name, sPic_Name, sEmail, sGroup_Data;

            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
            {
                return;
            }

            //=====
            SqlDataReader dr_1 = null;

            //===== Group Data 초기화 - 모두 지움      
            dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Group_Data(txt_Group_ID.Text.Trim(), DefaultType);
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {

                    sPtn_Name = dr_1["PTN_NAME"].ToString().Trim();
                    sPic_Name = dr_1["pic"].ToString().Trim(); 
                    sEmail      = dr_1["EMAIL"].ToString().Trim();
                    sGroup_Data = dr_1["GROUP_DATA"].ToString().Trim().Replace(txt_Group_ID.Text.Trim(), "");
                    sResult = f_om_ptn_mail_body.update_PTN_Group_Main(sPtn_Name, sPic_Name, sEmail, sGroup_Data);
                }
            }
            dr_1.Close();

            //===== Mail Data 제거
            if (txt_Group_ID.Text.Trim() != "")
                sResult = f_om_ptn_mail_group.delete_PTN_Mail_Group(txt_Group_ID.Text.Trim());

            //===== 입력창 초기화
            cmd_New_Click(null, null);

            //===== Group ID 정보 가져오기
            Group_Mail_Search();

            //===== Group에 해당하는 메일 주소 가져오기
            grd_List_Group_View_Click(null, null);
        }

        private void grd_List_View_DoubleClick(object sender, EventArgs e)
        {
            int iRowHandle, iHandle;
            string sField_Name, sEmail, sNation_id, sPtn_Name, sPIC, sSeq, sW_ID, sNot_Used, sNot_Send;

            //==== 선택한 그룹메일이 사용자가 만든 그룹이 아닌경우 접근 차단
            iRowHandle = grd_List_Group_View.FocusedRowHandle;
            if (iRowHandle >= 0)
            {
                sW_ID = grd_List_Group_View.GetRowCellValue(iRowHandle, "w_id").ToString();
                if (Common.comVarUserID != sW_ID)
                {
                    return;
                }
            }
        
            iRowHandle = grd_List_View.FocusedRowHandle;
            sField_Name = grd_List_View.FocusedColumn.FieldName;
            if (txt_Group_ID.Text == "")
            {
                XtraMessageBox.Show("Please select a Group Name....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
            

            if (iRowHandle >= 0)
            {
                if (sField_Name == "email")
                {
                    sEmail = grd_List_View.GetRowCellValue(iRowHandle, "email").ToString().Trim();
                    sNation_id = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString().Trim();
                    sPIC = grd_List_View.GetRowCellValue(iRowHandle, "pic").ToString().Trim();
                    sPtn_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString().Trim();
                    sNot_Used = grd_List_View.GetRowCellValue(iRowHandle, "not_used").ToString().Trim();
                    sNot_Send = grd_List_View.GetRowCellValue(iRowHandle, "not_send").ToString().Trim();

                    //==== 이미 등록되어 있는 이메일인지 체크                   
                    for (int i = 0; i <= grd_List_GroupMail_View.DataRowCount - 1; i++)
                    {
                        if (sEmail == grd_List_GroupMail_View.GetRowCellValue(i, "email").ToString().Trim())
                        {
                            XtraMessageBox.Show("This email is already registered....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            return;
                        }
                    }

                    grd_List_GroupMail_View.AddNewRow();
                    iHandle = grd_List_GroupMail_View.GetRowHandle(grd_List_GroupMail_View.DataRowCount);

                    //=====
                    if (grd_List_GroupMail_View.IsNewItemRow(iHandle))
                    {
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["nation_id"], sNation_id);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["ptn_name"], sPtn_Name);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["pic"], sPIC);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["email"], sEmail);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["not_used"], sNot_Used);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["not_send"], sNot_Send);
                    }

                    grd_List_GroupMail_View.RefreshData();
                    Application.DoEvents();

                    for (int i = 0; i < grd_List_GroupMail_View.DataRowCount; i++)
                    {
                        sSeq = (i + 1).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");

                        iHandle = grd_List_GroupMail_View.GetRowHandle(i);
                        grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["seq"], sSeq);
                    }

                    grd_List_GroupMail_View.RefreshData();
                    Application.DoEvents();
                }
                else
                {
                    XtraMessageBox.Show("Please select an Email Address...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }
            }
        }

        private void grd_List_GroupMail_View_DoubleClick(object sender, EventArgs e)
        {
            int iRowHandle, iHandle;
            string sSeq, sW_ID;

            //==== 선택한 그룹메일이 사용자가 만든 그룹이 아닌경우 접근 차단
            iRowHandle = grd_List_Group_View.FocusedRowHandle;
            if (iRowHandle >= 0)
            {
                sW_ID = grd_List_Group_View.GetRowCellValue(iRowHandle, "w_id").ToString();
                if (Common.comVarUserID != sW_ID)
                {
                    return;
                }
            }


            iRowHandle = grd_List_GroupMail_View.FocusedRowHandle;
            if (txt_Group_ID.Text == "")
            {
                XtraMessageBox.Show("Please select a Group Name....!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (iRowHandle >= 0)
            {
                grd_List_GroupMail_View.DeleteRow(iRowHandle);

                grd_List_GroupMail_View.RefreshData();
                Application.DoEvents();

                for (int i = 0; i < grd_List_GroupMail_View.DataRowCount; i++)
                {
                    sSeq = (i + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    iHandle = grd_List_GroupMail_View.GetRowHandle(i);
                    grd_List_GroupMail_View.SetRowCellValue(iHandle, grd_List_GroupMail_View.Columns["seq"], sSeq);
                }

                grd_List_GroupMail_View.RefreshData();
                Application.DoEvents();
            }
            else
            {
                XtraMessageBox.Show("Please select an Email Address...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }
        }



    }
}