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
    public partial class frmPTN_MNG_3 : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_POPUP = new DataTable();
        DataTable _tbl = new DataTable();
        DataTable _tbl_Airport = new DataTable();
        DataTable _tbl_Seaport = new DataTable();
        DataTable _tbl_Email = new DataTable();

        //===== Open Data
        string Open_Data = "N";

        public frmPTN_MNG_3()
        {
            //=====
            InitializeComponent();

            //===== 초기화
            CreateTable();
            Create_Airport_Table();
            Create_Seaport_Table();
            Create_Email_Table();

        }

        private void CreateTable()
        {
            //=====
            _tbl.Columns.Add("ptn_name", typeof(string));
            _tbl.Columns.Add("nation_id", typeof(string));
            _tbl.Columns.Add("nation_name", typeof(string));            
            _tbl.Columns.Add("flogis_id", typeof(string));
            _tbl.Columns.Add("flogis_ename", typeof(string));           
            _tbl.Columns.Add("not_used", typeof(string));
        }

        private void Create_Airport_Table()
        {
            //=====
            _tbl_Airport.Columns.Add("seq", typeof(string));
            _tbl_Airport.Columns.Add("port_id", typeof(string));
            _tbl_Airport.Columns.Add("port_name", typeof(string));
            _tbl_Airport.Columns.Add("basic_point", typeof(string));  
        }

        private void Create_Seaport_Table()
        {
            //=====
            _tbl_Seaport.Columns.Add("seq", typeof(string));
            _tbl_Seaport.Columns.Add("port_id", typeof(string));
            _tbl_Seaport.Columns.Add("port_name", typeof(string));
            _tbl_Seaport.Columns.Add("basic_point", typeof(string));
        }

        private void Create_Email_Table()
        {
            //=====
            _tbl_Email.Columns.Add("seq", typeof(string));            
            _tbl_Email.Columns.Add("pic", typeof(string));
            _tbl_Email.Columns.Add("email", typeof(string));           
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
            pop_Customer_ID.Text = "";
            txt_Customer_Name.Text = "";
            pop_Nation_ID.Text = "";
            txt_Nation_Name.Text = "";
            pop_Airport_ID.Text = "";
            txt_Airport_Name.Text = "";
            txt_Airport_Basic_Point.Text = "";            
            pop_Seaport_ID.Text = "";
            txt_Seaport_Name.Text = "";
            txt_Seaport_Basic_Point.Text = "";
            txt_PIC.Text = "";
            txt_EMail.Text = "";
            chk_Not_Used.Checked = false;

            _tbl_Email.Clear();
            _tbl_Airport.Clear();
            _tbl_Seaport.Clear();            

            Application.DoEvents();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            //=====
            string sResult;
            string sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail;
            string sFlogis_ID = "", sFlogis_Name = "", sAir_Basic_Point = "", sSea_Basic_Point = "", sChk_Not_Used = "";
            string sAirport_ID, sAirport_Name, sSeaport_ID, sSeaport_Name;
            string sDuplicate = "N";
            string sAirport_Basic_Point, sSeaport_Basic_Point;

            SqlDataReader dr_1 = null;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" || pop_Nation_ID.Text.Trim() == "" || txt_Nation_Name.Text.Trim() == "" )
            {
                XtraMessageBox.Show("저장 조건이 충분하지 않습니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            if (Open_Data == "Y")
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to update it...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

                //=====
                sPTN_Name = txt_PTN_Name.Text.Trim();
                sNation_ID = pop_Nation_ID.Text.Trim();
                sNation_Name = txt_Nation_Name.Text.Trim();
                sFlogis_ID = pop_Customer_ID.Text.Trim();
                sFlogis_Name = txt_Customer_Name.Text.Trim();                

                if (chk_Not_Used.Checked == true)
                    sChk_Not_Used = "Y";

                //===== 파트너 기초 데이터 수정
                sResult = f_om_ptn_main.update_PTN_Main(sPTN_Name, sNation_ID, sNation_Name, sFlogis_ID, sFlogis_Name, sChk_Not_Used);


                //===== Mail Data 제거
                sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body(sPTN_Name);
                //===== Mail Data 생성
                for (int i = 0; i <= grd_List_Email_View.DataRowCount - 1; i++)
                {
                    sPIC = grd_List_Email_View.GetRowCellValue(i, "pic").ToString().Trim();
                    sEMail = grd_List_Email_View.GetRowCellValue(i, "email").ToString().Trim();
                    sResult = f_om_ptn_mail_body.save_PTN_Mail_Body(sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail);
                }


                //===== Airport Data 제거
                sResult = f_om_ptn_airport.delete_PTN_Airport(sPTN_Name);
                //===== Airport Data 생성
                for (int i = 0; i <= grd_List_Airport_View.DataRowCount - 1; i++)
                {
                    sAirport_ID = grd_List_Airport_View.GetRowCellValue(i, "port_id").ToString().Trim();
                    sAirport_Name = grd_List_Airport_View.GetRowCellValue(i, "port_name").ToString().Trim();
                    sAirport_Basic_Point = grd_List_Airport_View.GetRowCellValue(i, "basic_point").ToString().Trim();
                    sResult = f_om_ptn_airport.save_PTN_Airport(sPTN_Name, sAirport_ID, sAirport_Name, sAirport_Basic_Point);
                }


                //===== Seaport Data 제거
                sResult = f_om_ptn_seaport.delete_PTN_Seaport(sPTN_Name);
                //===== Seaport Data 생성
                for (int i = 0; i <= grd_List_Seaport_View.DataRowCount - 1; i++)
                {
                    sSeaport_ID = grd_List_Seaport_View.GetRowCellValue(i, "port_id").ToString().Trim();
                    sSeaport_Name = grd_List_Seaport_View.GetRowCellValue(i, "port_name").ToString().Trim();
                    sSeaport_Basic_Point = grd_List_Seaport_View.GetRowCellValue(i, "basic_point").ToString().Trim();
                    sResult = f_om_ptn_seaport.save_PTN_Seaport(sPTN_Name, sSeaport_ID, sSeaport_Name, sSeaport_Basic_Point);
                }

                //===== 평가값 재계산 (초기 평가값이 수정되었을 경우를 가정하여)
                Re_Rating(sPTN_Name);

                //=====
                cmd_Clear_Click(null, null);

                //=====
                txt_PTN_Name.Text = sPTN_Name;

                cmd_Search_Click(null, null);
                Open_Data = "N"; // 수정 안되도록 

                //=====
                grd_List_View_Click(null, null);

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }
            else
            {
                DialogResult sYesNo = XtraMessageBox.Show("Would you like to save it...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel")
                {
                    return;
                }

                //===== 동일한 파트너명이 존재하는지 체크
                dr_1 = f_om_ptn_main.get_PTN_Main(txt_PTN_Name.Text.Trim());
                if (dr_1.HasRows)
                {
                    sDuplicate = "Y";
                }
                dr_1.Close();

                if (sDuplicate == "Y")
                {
                    XtraMessageBox.Show("이미 등록된 Partner Name 입니다...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    return;
                }

                //=====
                Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
                
                //=====
                sPTN_Name = txt_PTN_Name.Text.Trim();
                sNation_ID = pop_Nation_ID.Text.Trim();
                sNation_Name = txt_Nation_Name.Text.Trim();
                sFlogis_ID = pop_Customer_ID.Text.Trim();
                sFlogis_Name = txt_Customer_Name.Text.Trim();               

                if (chk_Not_Used.Checked == true)
                    sChk_Not_Used = "Y";

                //===== 파트너 기초 데이터 생성
                sResult = f_om_ptn_main.save_PTN_Main(sPTN_Name, sNation_ID, sNation_Name, sFlogis_ID, sFlogis_Name, sChk_Not_Used);


                //===== Mail Data 제거
                sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body(sPTN_Name);
                //===== Mail Data 생성
                for (int i = 0; i <= grd_List_Email_View.DataRowCount - 1; i++)
                {
                    sPIC = grd_List_Email_View.GetRowCellValue(i, "pic").ToString().Trim();
                    sEMail = grd_List_Email_View.GetRowCellValue(i, "email").ToString().Trim();
                    sResult = f_om_ptn_mail_body.save_PTN_Mail_Body(sPTN_Name, sNation_ID, sNation_Name, sPIC, sEMail);
                }


                //===== Airport Data 제거
                sResult = f_om_ptn_airport.delete_PTN_Airport(sPTN_Name);
                //===== Airport Data 생성
                for (int i = 0; i <= grd_List_Airport_View.DataRowCount - 1; i++)
                {
                    sAirport_ID = grd_List_Airport_View.GetRowCellValue(i, "port_id").ToString().Trim();
                    sAirport_Name = grd_List_Airport_View.GetRowCellValue(i, "port_name").ToString().Trim();
                    sAirport_Basic_Point = grd_List_Airport_View.GetRowCellValue(i, "basic_point").ToString().Trim();
                    //===== 처음 저장하는 경우 Basic Point를 Point에 넣는다.
                    sResult = f_om_ptn_airport.save_PTN_Airport_First(sPTN_Name, sAirport_ID, sAirport_Name, sAirport_Basic_Point);
                }


                //===== Seaport Data 제거
                sResult = f_om_ptn_seaport.delete_PTN_Seaport(sPTN_Name);
                //===== Seaport Data 생성
                for (int i = 0; i <= grd_List_Seaport_View.DataRowCount - 1; i++)
                {
                    sSeaport_ID = grd_List_Seaport_View.GetRowCellValue(i, "port_id").ToString().Trim();
                    sSeaport_Name = grd_List_Seaport_View.GetRowCellValue(i, "port_name").ToString().Trim();
                    sSeaport_Basic_Point = grd_List_Seaport_View.GetRowCellValue(i, "basic_point").ToString().Trim();
                    //===== 처음 저장하는 경우 Basic Point를 Point에 넣는다.
                    sResult = f_om_ptn_seaport.save_PTN_Seaport_First(sPTN_Name, sSeaport_ID, sSeaport_Name, sSeaport_Basic_Point);
                }


                //=====
                cmd_Clear_Click(null, null);

                //=====
                txt_PTN_Name.Text = sPTN_Name;               

                cmd_Search_Click(null, null);

                Open_Data = "N"; // 수정 안되도록 

                //=====
                Cursor.Current = Cursors.Default; Application.DoEvents();
            }

            

            
        }

        //===== 평가값 재 계산
        private void Re_Rating(string Ptn_Name)
        {
            string sResult = "";           
            int iAir_Rating_Point = 0, iAir_Rating_Total_Point = 0;
            int iSea_Rating_Point = 0, iSea_Rating_Total_Point = 0;

            //=====
            SqlDataReader dr_1 = null, dr_2 = null;

            //===== 항공 운송 평가 Port별 재계산            
            dr_2 = f_om_ptn_airport.get_PTN_Airport(Ptn_Name);
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    iAir_Rating_Point = 0;

                    //===== 평가 취합
                    dr_1 = f_om_ptn_point_log.get_PTN_Port_Point_Log(Ptn_Name, "A", dr_2["airport_id"].ToString().Trim());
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

                    //===== 평가 계산
                    if (dr_2["basic_point"].ToString().Trim() != "")
                        iAir_Rating_Total_Point = int.Parse(dr_2["basic_point"].ToString().Trim()) + iAir_Rating_Point;
                    else
                        iAir_Rating_Total_Point = iAir_Rating_Point;

                    //===== 평가 저장
                    sResult = f_om_ptn_airport.update_PTN_Port_Point(Ptn_Name, iAir_Rating_Total_Point.ToString(), dr_2["airport_id"].ToString().Trim());
                    
                }
            }
            dr_2.Close();

            //===== 해상 운송 평가 Port별 재계산
            dr_2 = f_om_ptn_seaport.get_PTN_Seaport(Ptn_Name);
            if (dr_2.HasRows)
            {
                while (dr_2.Read())
                {
                    iSea_Rating_Point = 0;

                    //===== 평가 취합
                    dr_1 = f_om_ptn_point_log.get_PTN_Port_Point_Log(Ptn_Name, "S", dr_2["seaport_id"].ToString().Trim());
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
                     //===== 평가 계산
                    if (dr_2["basic_point"].ToString().Trim() != "")
                        iSea_Rating_Total_Point = int.Parse(dr_2["basic_point"].ToString().Trim()) + iSea_Rating_Point;
                    else
                        iSea_Rating_Total_Point = iSea_Rating_Point;

                    //===== 평가 저장
                    sResult = f_om_ptn_seaport.update_PTN_Port_Point(Ptn_Name, iSea_Rating_Total_Point.ToString(), dr_2["seaport_id"].ToString().Trim());
                }
            }
            dr_2.Close();           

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
            string sPTN_Name;

            //=====
            if (txt_PTN_Name.Text.Trim() == "" )
            {
                XtraMessageBox.Show("Partner Name을 입력하세요...!   .", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                return;
            }

            //=====
            DialogResult sYesNo = XtraMessageBox.Show("Would you like to delete it...?   ", "[ delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel")
                return;

            //=====
            sPTN_Name = txt_PTN_Name.Text.Trim();           

            //===== 자료 삭제
            sResult = f_om_ptn_main.delete_PTN_Main(sPTN_Name);           
            sResult = f_om_ptn_mail_body.delete_PTN_Mail_Body(sPTN_Name);
            sResult = f_om_ptn_airport.delete_PTN_Airport(sPTN_Name);
            sResult = f_om_ptn_seaport.delete_PTN_Seaport(sPTN_Name);

            //=====
            cmd_Clear_Click(null, null);   
        
            //=====
            XtraMessageBox.Show("정삭적으로 삭제처리가 되었습니다...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            //=====
            cmd_Search_Click(null, null);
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
                    sNot_Used = dr_1["NOT_USED"].ToString().Trim();                   
                  
                    //=====
                    main_Display_DataSet(sNation_ID, sNation_Name, sPTN_Name, sFlogis_ID, sFlogis_Ename, sNot_Used);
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

        private void main_Display_DataSet(string sArg_Nation_ID, string sArg_Nation_Name, string sArg_PTN_Name, string sArg_Flogis_ID, string sArg_Flogis_Ename, string sArg_Not_Used)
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
            if (sArg_Not_Used=="Y")
                dt_row["not_used"] = "사용중지";
            
            _tbl.Rows.Add(dt_row);
        }

        private void frmPTN_MNG_Load(object sender, EventArgs e)
        {
            grd_List_Airport.DataSource = _tbl_Airport;
            grd_List_Seaport.DataSource = _tbl_Seaport;
            grd_List_Email.DataSource = _tbl_Email;
        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sPTN_Name = "", sNation_ID = "", sNation_Name = "", sFlogis_ID = "", sFlogis_Name = "";
            string sPIC = "", sEmail = "", sSeq = "", sAir_Basic_Point = "", sSea_Basic_Point ="";
            string sAirport_ID = "", sAirport_Name = "", sSeaport_ID = "", sSeaport_Name = "", sNot_used = "";
            string sAirport_Basic_Point, sSeaport_Basic_Point;

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            
            cmd_Clear_Click(null, null);

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                //=====
                Open_Data = "Y";
                txt_PTN_Name.Properties.ReadOnly = true;

                sNation_ID = grd_List_View.GetRowCellValue(iRowHandle, "nation_id").ToString();
                sNation_Name = grd_List_View.GetRowCellValue(iRowHandle, "nation_name").ToString();
                sPTN_Name = grd_List_View.GetRowCellValue(iRowHandle, "ptn_name").ToString();
                sFlogis_ID = grd_List_View.GetRowCellValue(iRowHandle, "flogis_id").ToString();
                sFlogis_Name = grd_List_View.GetRowCellValue(iRowHandle, "flogis_ename").ToString();                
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

                //===== Email 가져오기
                _tbl_Email.Clear(); 
                Application.DoEvents();
                grd_List_Email.DataSource = null; 
                Application.DoEvents();
                               
                SqlDataReader dr_1 = null;
                int i = 1;
                dr_1 = f_om_ptn_mail_body.get_PTN_Mail_Body(txt_PTN_Name.Text.Trim());

                if (dr_1 == null) return;

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (i++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");                        
                        sPIC = dr_1["pic"].ToString().Trim();
                        sEmail = dr_1["email"].ToString().Trim();                       
                        //=====
                        Email_Display_DataSet(sSeq, sPIC, sEmail);
                    }
                }
                dr_1.Close();
                grd_List_Email.DataSource = _tbl_Email;
                grd_List_Email_View.RefreshData();
                grd_List_Email.RefreshDataSource();
                grd_List_Email_View.FocusedRowHandle = 0;


                //===== Air Port 가져오기
                _tbl_Airport.Clear();
                Application.DoEvents();
                grd_List_Airport.DataSource = null;
                Application.DoEvents();

                dr_1 = null;
                i = 1;
                dr_1 = f_om_ptn_airport.get_PTN_Airport(txt_PTN_Name.Text.Trim());

                if (dr_1 == null) return;

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (i++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");
                        sAirport_ID = dr_1["airport_id"].ToString().Trim();
                        sAirport_Name = dr_1["airport_name"].ToString().Trim();
                        sAirport_Basic_Point = dr_1["basic_point"].ToString().Trim();
                        //=====
                        Airport_Display_DataSet(sSeq, sAirport_ID, sAirport_Name, sAirport_Basic_Point);
                    }
                }
                dr_1.Close();
                grd_List_Airport.DataSource = _tbl_Airport;
                grd_List_Airport_View.RefreshData();
                grd_List_Airport.RefreshDataSource();
                grd_List_Airport_View.FocusedRowHandle = 0;

                //===== Sea Port 가져오기
                _tbl_Seaport.Clear();
                Application.DoEvents();
                grd_List_Seaport.DataSource = null;
                Application.DoEvents();

                dr_1 = null;
                i = 1;
                dr_1 = f_om_ptn_seaport.get_PTN_Seaport(txt_PTN_Name.Text.Trim());

                if (dr_1 == null) return;

                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        //=====
                        sSeq = (i++).ToString();
                        sSeq = Int32.Parse(sSeq).ToString("00");
                        sSeaport_ID = dr_1["seaport_id"].ToString().Trim();
                        sSeaport_Name = dr_1["seaport_name"].ToString().Trim();
                        sSeaport_Basic_Point = dr_1["basic_point"].ToString().Trim();
                        //=====
                        Seaport_Display_DataSet(sSeq, sSeaport_ID, sSeaport_Name, sSeaport_Basic_Point);
                    }
                }
                dr_1.Close();
                grd_List_Seaport.DataSource = _tbl_Seaport;
                grd_List_Seaport_View.RefreshData();
                grd_List_Seaport.RefreshDataSource();
                grd_List_Seaport_View.FocusedRowHandle = 0;
               
            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void Email_Display_DataSet(string sArg_SEQ, string sArg_PIC, string sArg_Email)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Email.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["pic"] = sArg_PIC;
            dt_row["email"] = sArg_Email;
           
            _tbl_Email.Rows.Add(dt_row);
        }       

        private void Airport_Display_DataSet(string sArg_SEQ, string sArg_Airport_ID, string sArg_Airport_Name, string sArg_Airport_Basic_Point)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Airport.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["port_id"] = sArg_Airport_ID;
            dt_row["port_name"] = sArg_Airport_Name;
            dt_row["basic_point"] = sArg_Airport_Basic_Point;

            _tbl_Airport.Rows.Add(dt_row);
        }

        private void Seaport_Display_DataSet(string sArg_SEQ, string sArg_Seaport_ID, string sArg_Seaport_Name, string sArg_Seaport_Basic_Point)
        {
            //=====
            DataRow dt_row = null;

            //=====
            dt_row = _tbl_Seaport.NewRow();

            dt_row["seq"] = sArg_SEQ;
            dt_row["port_id"] = sArg_Seaport_ID;
            dt_row["port_name"] = sArg_Seaport_Name;
            dt_row["basic_point"] = sArg_Seaport_Basic_Point;

            _tbl_Seaport.Rows.Add(dt_row);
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

        private void pop_Airport_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Airport_ID.Properties.PopupControl = pop_Help1;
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
        }

        private void pop_Seaport_ID_Enter(object sender, EventArgs e)
        {
            //=====
            pop_Seaport_ID.Properties.PopupControl = pop_Help1;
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
        }

        private void cmd_Airport_Insert_Click(object sender, EventArgs e)
        {
            if (txt_PTN_Name.Text == "")
            {
                txt_PTN_Name.Focus();
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {

                if (pop_Airport_ID.Text == "")
                    return;

                int iHandle;
                string sSeq = "";

                grd_List_Airport_View.AddNewRow();
                iHandle = grd_List_Airport_View.GetRowHandle(grd_List_Airport_View.DataRowCount);
                
                //=====
                if (grd_List_Airport_View.IsNewItemRow(iHandle))
                {
                    grd_List_Airport_View.SetRowCellValue(iHandle, grd_List_Airport_View.Columns[1], pop_Airport_ID.Text.Trim());
                    grd_List_Airport_View.SetRowCellValue(iHandle, grd_List_Airport_View.Columns[2], txt_Airport_Name.Text.Trim());
                    grd_List_Airport_View.SetRowCellValue(iHandle, grd_List_Airport_View.Columns[3], txt_Airport_Basic_Point.Text.Trim());      
                }
                //=====
                pop_Airport_ID.Text = "";
                txt_Airport_Name.Text = "";
                txt_Airport_Basic_Point.Text = "";

                grd_List_Airport_View.RefreshData();
                Application.DoEvents();

                for (int i = 0; i < grd_List_Airport_View.DataRowCount; i++)
                {
                    sSeq = (i + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    iHandle = grd_List_Airport_View.GetRowHandle(i);
                    grd_List_Airport_View.SetRowCellValue(iHandle, grd_List_Airport_View.Columns[0], sSeq);
                }

                grd_List_Airport_View.RefreshData();
                Application.DoEvents();
            }
        }

        private void cmd_Seaport_Insert_Click(object sender, EventArgs e)
        {
            if (txt_PTN_Name.Text == "")
            {
                txt_PTN_Name.Focus();
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                if (pop_Seaport_ID.Text == "")
                    return;

                int iHandle;
                string sSeq = "";

                grd_List_Seaport_View.AddNewRow();
                iHandle = grd_List_Seaport_View.GetRowHandle(grd_List_Seaport_View.DataRowCount);

                //=====
                if (grd_List_Seaport_View.IsNewItemRow(iHandle))
                {
                    grd_List_Seaport_View.SetRowCellValue(iHandle, grd_List_Seaport_View.Columns[1], pop_Seaport_ID.Text.Trim());
                    grd_List_Seaport_View.SetRowCellValue(iHandle, grd_List_Seaport_View.Columns[2], txt_Seaport_Name.Text.Trim());
                    grd_List_Seaport_View.SetRowCellValue(iHandle, grd_List_Seaport_View.Columns[3], txt_Seaport_Basic_Point.Text.Trim());
                }
                //=====
                pop_Seaport_ID.Text = "";
                txt_Seaport_Name.Text = "";
                txt_Seaport_Basic_Point.Text = "";

                grd_List_Seaport_View.RefreshData();
                Application.DoEvents();

                for (int i = 0; i < grd_List_Seaport_View.DataRowCount; i++)
                {
                    sSeq = (i + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    iHandle = grd_List_Seaport_View.GetRowHandle(i);
                    grd_List_Seaport_View.SetRowCellValue(iHandle, grd_List_Seaport_View.Columns[0], sSeq);
                }

                grd_List_Seaport_View.RefreshData();
                Application.DoEvents();
            }
        }

        private void cmd_Airport_Delete_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_PTN_Name.Text == "")
            {               
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            else
                grd_List_Airport_View.DeleteRow(grd_List_Airport_View.FocusedRowHandle);
        }

        private void cmd_Seaport_Delete_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_PTN_Name.Text == "")
            {
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            else
                grd_List_Seaport_View.DeleteRow(grd_List_Seaport_View.FocusedRowHandle);
        }

        private void cmd_Email_Insert_Click(object sender, EventArgs e)
        {
            if (txt_PTN_Name.Text == "")
            {
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (txt_PIC.Text == "" || txt_EMail.Text == "")
            {                
                XtraMessageBox.Show(" PIC and Email is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            else
            {
                int iHandle;
                string sSeq = "";

                grd_List_Email_View.AddNewRow();
                iHandle = grd_List_Email_View.GetRowHandle(grd_List_Email_View.DataRowCount);

                //=====
                if (grd_List_Email_View.IsNewItemRow(iHandle))
                {
                    grd_List_Email_View.SetRowCellValue(iHandle, grd_List_Email_View.Columns[1], txt_PIC.Text.Trim());
                    grd_List_Email_View.SetRowCellValue(iHandle, grd_List_Email_View.Columns[2], txt_EMail.Text.Trim());
                }
                //=====
                txt_PIC.Text = "";
                txt_EMail.Text = "";

                grd_List_Email_View.RefreshData();
                Application.DoEvents();

                for (int i = 0; i < grd_List_Email_View.DataRowCount; i++)
                {
                    sSeq = (i + 1).ToString();
                    sSeq = Int32.Parse(sSeq).ToString("00");

                    iHandle = grd_List_Email_View.GetRowHandle(i);
                    grd_List_Email_View.SetRowCellValue(iHandle, grd_List_Email_View.Columns[0], sSeq);
                }

                grd_List_Email_View.RefreshData();
                Application.DoEvents();
            }
        }

        private void cmd_Email_Delete_Click(object sender, EventArgs e)
        {
            //=====
            if (txt_PTN_Name.Text == "")
            {
                XtraMessageBox.Show(" Partner Name is required. ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            else
                grd_List_Email_View.DeleteRow(grd_List_Email_View.FocusedRowHandle);
        }

        private void cmd_New_Click(object sender, EventArgs e)
        {
            Open_Data = "N";
            txt_PTN_Name.Properties.ReadOnly = false;
            _tbl.Clear();
            cmd_Clear_Click(null, null);
        }

        

        
    }
}