using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using System.Data.SqlClient;
using OMS.SQL;
using F_LOGIS_CODE.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmCop_CAR_Input : DevExpress.XtraEditors.XtraForm
    {
        public delegate void FormSendDataHandler(Object obj);
        public event FormSendDataHandler FormSendEvent;

        string sParentFrm = "";
        string sOP_Date = "", sCar_Reg_No = "";

        DataTable _tbl = new DataTable();
        DataTable dt_Cust, dt_User;

        private DataTable CreateTable()
        {
            _tbl.Columns.Add("seq", typeof(string));
            _tbl.Columns.Add("op_date", typeof(string));
            _tbl.Columns.Add("car_reg_no", typeof(string));
            _tbl.Columns.Add("car_type", typeof(string));
            _tbl.Columns.Add("op_id", typeof(string));
            _tbl.Columns.Add("op_name", typeof(string));
            _tbl.Columns.Add("op_classification", typeof(string));
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("dest", typeof(string));
            _tbl.Columns.Add("dest_nu_km", typeof(string));
            _tbl.Columns.Add("remark", typeof(string));
            _tbl.Columns.Add("w_id", typeof(string));

            return _tbl;
        }

        private void Grid_Clear()
        {
            dt_Cust.Clear();
            grd_List.DataSource = null;
            //grd_List.DataSource = dt_Cust;
        }

        private void Form_Clear()
        {
            txt_seq.Text = "";
            cbo_Classification.Text = "업무용";
            txt_Dest_Nu_Km.Text = "";
            txt_Dest.Text = "";
            pop_Cust_ID.Text = "";
            txt_Cust_Name.Text = "";
            pop_OP_ID.Text = Common.comVarUserID;
            txt_OP_Name.Text = Common.comVarUser_K_Name;
            mem_Remark.Text = "";


        }
        public frmCop_CAR_Input(SqlDataReader dr_1, string sArg_ParentFrm)
        {
            

            InitializeComponent();

            grd_List.DataSource = CreateTable();
            sParentFrm = sArg_ParentFrm;

            txt_seq.Properties.ReadOnly = true;

            if (sParentFrm == "scheduler")
            {
                dtm_OP_Date.Properties.ReadOnly= true;
                cbo_Car_ID.Properties.ReadOnly = true;
            }
            else
            {
                dtm_OP_Date.Properties.ReadOnly = false;
                cbo_Car_ID.Properties.ReadOnly = false;
                dtm_OP_Date.Text = Common.convert_8_DateTime(Common.GetSystemDate());
                pop_OP_ID.Text = Common.comVarUserID;
                txt_OP_Name.Text = Common.comVarUser_K_Name;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();

            if (dr_1 != null)
            {
                if (dr_1.HasRows)
                {
                    dr_1.Read();

                    sOP_Date = dr_1["op_date"].ToString().Trim();
                    sCar_Reg_No = dr_1["car_reg_no"].ToString().Trim();
                    
                    Search_Sub_Grid(sOP_Date, sCar_Reg_No);
                }
                dr_1.Close();


            }

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void frmCop_CAR_Input_Load(object sender, EventArgs e)
        {
            SqlDataReader dr_CarID;

            //=====
            dr_CarID = f_sl_cop_car_kind.get_Car_Id();

            if (dr_CarID.HasRows)
            {
                while (dr_CarID.Read())
                {
                    cbo_Car_ID.Properties.Items.Add(dr_CarID["car_reg_no_1"].ToString().Trim());
                }
            }
            dr_CarID.Close();

            //======
            //if (Common.comVarUserDEPT == "전산팀" || Common.comVarUserDEPT =="관리팀") cbo_Classification.Enabled = true;
           Application.DoEvents();
        }

        private void Search_Sub_Grid(string sArg_OP_Date, string sArg_Car_Reg_No)
        {
            SqlDataReader dr_Sub,dr_Car;
            int iRowHandle=0;

            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            Common.grid_Clear(grd_List, _tbl); Application.DoEvents();

            dr_Sub = f_sl_cop_car_sub.get_Cop_Car_Sub(sArg_OP_Date, sArg_Car_Reg_No);

            if (dr_Sub.HasRows)
            {
                while (dr_Sub.Read())
                {
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
                    
                    grd_List_View.SetRowCellValue(iRowHandle, "seq", dr_Sub["seq"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_date", Common.convert_8_DateTime(dr_Sub["op_date"].ToString().Trim()));
                    grd_List_View.SetRowCellValue(iRowHandle, "car_reg_no", dr_Sub["car_reg_no"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_id", dr_Sub["op_id"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_name", dr_Sub["op_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "op_classification", dr_Sub["op_classification"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_id", dr_Sub["cust_id"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", dr_Sub["cust_name"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "dest", dr_Sub["dest"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "dest_nu_km", dr_Sub["dest_nu_km"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "remark", dr_Sub["remark"].ToString().Trim());
                    grd_List_View.SetRowCellValue(iRowHandle, "w_id", dr_Sub["w_id"].ToString().Trim());

                }
            }
            dr_Sub.Close();

            grd_List_View.AddNewRow();
            grd_List_View.RefreshData();
            grd_List.RefreshDataSource();
            grd_List_View.FocusedRowHandle = 0;

            Application.DoEvents();

            grd_List_View_Click(null, null);

            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void pop_Cust_Properties_Popup(object sender, EventArgs e)
        {
            //=====
            Cursor.Current = Cursors.WaitCursor;

            dt_Cust = f_co_customer.get_Customer();

            grd_Help1_View.Columns[0].FieldName = "cust_id";
            grd_Help1_View.Columns[1].FieldName = "cust_kname";
            grd_Help1.DataSource = dt_Cust;
            grd_Help1_View.FocusedRowHandle = 0;

            lbl_Title.Text = "[ CUSTOMER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();

            //=====
            Cursor.Current = Cursors.Default; Application.DoEvents();
        }

        private void mem_Desc_Properties_EditValueChanged(object sender, EventArgs e)
        {

        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }

        private void grd_List_View_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle=0;
            string sSEQ = "", sOP_ID = "", sOP_Name = "", sOP_Classification = "", sCust_ID = "", sCust_Name = "", sDest = "", sDest_Nu_Km = "", sRemark = "";
            string sOP_Date1 = "";//, sCar_Reg_No = "";

            //=====
            iRowHandle = grd_List_View.FocusedRowHandle;

            if (iRowHandle >= 0)
            {
                if (sParentFrm != "scheduler")
                {
                    sCar_Reg_No = grd_List_View.GetRowCellValue(iRowHandle, "car_reg_no").ToString().Trim();
                    sOP_Date1 = grd_List_View.GetRowCellValue(iRowHandle, "op_date").ToString().Trim();
                }
                else
                {
                    sOP_Date1 = sOP_Date;
                }

                sSEQ = grd_List_View.GetRowCellValue(iRowHandle, "seq").ToString().Trim();
                sOP_ID = grd_List_View.GetRowCellValue(iRowHandle, "op_id").ToString().Trim();
                sOP_Name = grd_List_View.GetRowCellValue(iRowHandle, "op_name").ToString().Trim();
                sOP_Classification = grd_List_View.GetRowCellValue(iRowHandle, "op_classification").ToString().Trim();

                if (sOP_Classification == "") sOP_Classification = "업무용";

                if (sSEQ == "")
                {
                    sOP_ID = Common.comVarUserID;
                    sOP_Name = Common.comVarUser_K_Name;
                }

                sCust_ID = grd_List_View.GetRowCellValue(iRowHandle, "cust_id").ToString().Trim();
                sCust_Name = grd_List_View.GetRowCellValue(iRowHandle, "cust_name").ToString().Trim();
                sDest = grd_List_View.GetRowCellValue(iRowHandle, "dest").ToString().Trim();
                sDest_Nu_Km = grd_List_View.GetRowCellValue(iRowHandle, "dest_nu_km").ToString().Trim();
                sRemark = grd_List_View.GetRowCellValue(iRowHandle, "remark").ToString().Trim();

                
                dtm_OP_Date.Text = sOP_Date1;
                cbo_Car_ID.Text = sCar_Reg_No;
                txt_Dest.Text = sDest;
                txt_Dest_Nu_Km.Text = sDest_Nu_Km;
                pop_Cust_ID.Text = sCust_ID;
                txt_Cust_Name.Text = sCust_Name;
                pop_OP_ID.Text = sOP_ID;
                txt_OP_Name.Text = sOP_Name;
                cbo_Classification.Text = sOP_Classification;
                mem_Remark.Text = sRemark;
                txt_seq.Text = sSEQ;

                //txt_seq.Focus();
                //pop_Cust_ID.Focus();
                //pop_OP_ID.Focus();
                txt_Dest.Focus();

                grd_List_View.RefreshData();
                grd_List.RefreshDataSource();
                Application.DoEvents();
            }
        }

        private void pop_Cust_ID_Enter(object sender, EventArgs e)
        {
            pop_Cust_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_Cust_ID_KeyDown(object sender, KeyEventArgs e)
        {
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_Cust_ID.Text == "")
                {
                    pop_Cust_ID.Text = "";
                    txt_Cust_Name.Text = "";
                    pop_Cust_ID.Focus();
                    return;
                }

                if (pop_Cust_ID.Text.Trim().ToUpper() == "TEMPSHIP")
                {
                    txt_Cust_Name.Properties.ReadOnly = false;
                }
                else
                {
                    DataTable dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                    if (dt_1.Rows.Count > 0)
                    {
                        if (dt_1.Rows[0]["STOP_CUST"].ToString().Trim() == "Y")
                        {
                            XtraMessageBox.Show("This customer is stop code ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                            pop_Cust_ID.Text = "";
                            dt_1.Dispose();
                            return;
                        }

                        txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString().Trim();
                    }
                    else
                    {
                        XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        txt_Cust_Name.Text = "";
                        pop_Cust_ID.Text = "";
                        pop_Cust_ID.Focus();
                    }
                    dt_1.Dispose();
                }
            }
        }

        private void grd_Help1_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sCode = null;
            string sName = null;
            string sTitle = null;

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_Help1_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                sCode = grd_Help1_View.GetRowCellValue(rowHandle, col_CODE1).ToString().Trim();
                sName = grd_Help1_View.GetRowCellValue(rowHandle, col_Name1).ToString().Trim();
            }

            //=====
            switch (lbl_Title.Text.Trim())
            {
                case "[ CUSTOMER CODE ]":
                    pop_Cust_ID.Text = sCode;
                    break;
                case "[ USER CODE ]" :
                    pop_OP_ID.Text = sCode;
                    break;
            }

            cmd_Close1_Click(null, null);
            //=====
            Cursor.Current = Cursors.Default;
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            pop_Cust_ID.ClosePopup();
            pop_OP_ID.ClosePopup();

        }

        private void grd_Help1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                grd_Help1_DoubleClick(null, null);

            }
        }

        private void txt_DESC_KeyDown(object sender, KeyEventArgs e)
        {
            string sTitle = "";
            sTitle = lbl_Title.Text.Trim();


            if (e.KeyCode == Keys.Enter)
            {
                switch (sTitle)
                {
                    case "[ CUSTOMER CODE ]":
                        search_Code_Grid_View("CUST_ID LIKE", "CUST_KNAME LIKE", "CUST_ENAME LIKE", "BUSINESS_NO LIKE", txt_DESC.Text.Trim(),"FOUR");
                        break;
                    case "[ USER CODE ]":
                        search_Code_Grid_View("USER_ID LIKE", "USER_KNAME LIKE", "USER_ENAME LIKE", "",  txt_DESC.Text.Trim(), "THREE");
                        break;
                }
                
            }
        }
        private void search_Code_Grid_View(string sArg_SQL_Text_1, string sArg_SQL_Text_2, string sArg_SQL_Text_3, string sArg_SQL_Text_4, string sArg_Key, string sArg_Flag)
        {
            DataRow[] dr_Imsi;

            switch (sArg_Flag)
            {
                case "THREE":
                    //=====
                    dr_Imsi = dt_User.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                      sArg_SQL_Text_3 + " '%" + sArg_Key + "%' ");

                    if (dr_Imsi.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                        
                    }
                    break;

                case "FOUR" :
                    //=====
                    dr_Imsi = dt_Cust.Select(sArg_SQL_Text_1 + " '%" + sArg_Key + "%' " + " OR " +
                                                           sArg_SQL_Text_2 + " '%" + sArg_Key + "%' " + " OR " +
                                                           sArg_SQL_Text_3 + " '%" + sArg_Key + "%' " + " OR " +
                                                           sArg_SQL_Text_4 + " '%" + sArg_Key + "%' ");
                    if (dr_Imsi.Length > 0)
                    {
                        DataTable dt_Imsi = dr_Imsi.CopyToDataTable();
                        grd_Help1.DataSource = dt_Imsi;
                    }
                    else
                    {
                        Grid_Clear(); Application.DoEvents();
                        dt_Cust = f_co_customer.get_Customer();
                        dt_User = f_co_user.Get_USER();
                    }
                    break;
            }

            
        }


        private void pop_OP_ID_Enter(object sender, EventArgs e)
        {
            pop_OP_ID.Properties.PopupControl = pop_Help1;
        }

        private void pop_OP_ID_KeyDown(object sender, KeyEventArgs e)
        {
            SqlDataReader dr_1;
            //=====
            if (e.KeyCode == Keys.Enter)
            {
                //=====
                if (pop_OP_ID.Text == "")
                {
                    pop_OP_ID.Text = "";
                    txt_OP_Name.Text = "";
                    pop_OP_ID.Focus();
                    return;
                }

                dr_1 = f_co_user.get_USER(pop_OP_ID.Text.Trim());

                //=====
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        txt_OP_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                    }
                }
                else
                {
                    XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_OP_Name.Text = "";
                    pop_OP_ID.Text = "";
                    pop_OP_ID.Focus();
                }
                dr_1.Close();
               
            }
        }

        private void pop_OP_ID_Properties_Popup(object sender, EventArgs e)
        {
            dt_User = f_co_user.Get_USER();

            grd_Help1_View.Columns[0].FieldName = "user_id";
            grd_Help1_View.Columns[1].FieldName = "user_kname";
            grd_Help1.DataSource = dt_User;

            lbl_Title.Text = "[ USER CODE ]";
            txt_DESC.Text = "";
            txt_DESC.Focus();
        }

        private void cmd_Save_Click(object sender, EventArgs e)
        {
            SqlDataReader dr_1, dr_Sub, dr_Next, dr_Prev_Max_Nu;
            string sSEQ="", sOP_ID = "", sOP_Name = "", sOP_Classification = "", sCust_ID = "", sCust_Name = "", sDest = "", sDest_Nu_Km = "", sRemark = "", sOP_Date = "", sCar_Reg_No = "", sWid = "";
            string sNext_SEQ, sNext_OP_Date, sNext_Car_Reg_No;
            string sSt_Dest_Nu_Km = "", sMax_Nu_KM="1", sBuy_Date="";
            int iMAX_SEQ = 1, iImsi_SEQ = 0, iRowHandle;
            DateTime dBuy_Date, dImsiDate, dTodayDate ;
            DialogResult sYesNo;

            //=====
            sSEQ = txt_seq.Text.Trim();
            sOP_Date = dtm_OP_Date.Text.Trim().Replace("-","");
            sOP_Classification = cbo_Classification.Text.Trim(); if (sOP_Classification == "") sOP_Classification = "업무용";
            sDest = txt_Dest.Text.Trim();
            sDest_Nu_Km = txt_Dest_Nu_Km.Text.Trim();
            sCar_Reg_No = cbo_Car_ID.Text.Trim();
            sCust_ID = pop_Cust_ID.Text.Trim();
            sCust_Name = txt_Cust_Name.Text.Trim();
            sOP_ID = pop_OP_ID.Text.Trim();
            sOP_Name = txt_OP_Name.Text.Trim();
            sRemark = mem_Remark.Text.Trim();

            iMAX_SEQ = grd_List_View.DataRowCount;

            //=====

            if (sOP_Date == "")
            {
                XtraMessageBox.Show("Please Insert Date...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_OP_Date.Focus();
                return;
            }
            if (sCar_Reg_No == "")
            {
                XtraMessageBox.Show("Please Insert Car Reg No...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                cbo_Car_ID.Focus();
                return;
            }
            
            if (sOP_ID == "")
            {
                XtraMessageBox.Show("Please Insert Operater ID...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                pop_OP_ID.Focus();
                return;
            }

            //===== 개인용, 출퇴근용 사용 권한 확인
            if (sOP_Classification == "개인용" || sOP_Classification == "출퇴근용")
            {
                if (Common.comVarUserDEPT != "전산팀" && Common.comVarUserDEPT != "관리팀" && Common.comVarUserID !="RKM")
                {
                    XtraMessageBox.Show("Only 'Business' is available. Please select a category again. \0\0\0\0\0   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    cbo_Classification.Focus();
                    return;
                }
            }

            //===== 차 구입 이전 날짜에 배차 불가.
            dr_1 = f_sl_cop_car_kind.get_Cop_Car_Kind_1(sCar_Reg_No);
            if (dr_1.HasRows)
            {
                dr_1.Read();
                sBuy_Date = dr_1["car_buy_date"].ToString().Trim();
                dBuy_Date=DateTime.Parse(Common.convert_8_DateTime(sBuy_Date));
                DateTime dImsi_Date=DateTime.Parse(dtm_OP_Date.Text.Trim());
                
                if (dBuy_Date >= dImsi_Date)
                {
                    XtraMessageBox.Show("차를 구입하기 이전 날짜에 배차 신청을 할 수 없습니다...!   ", "[ Save ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    dtm_OP_Date.Focus();
                    return;
                }
            }

            //===== sub에 데이터 없고 main에 데이터 없을 시 sub와 main 둘다 save. (스케줄러에 표시되지 않는 차량도 차량 배차 가능해야하므로 sub먼저 확인했음.)
            dr_Sub = f_sl_cop_car_sub.get_Cop_Car_Sub(sOP_Date, sCar_Reg_No);
            if (!dr_Sub.HasRows)
            {
                //====== 지난 날짜에 배차하는지 확인..몇몇분 제외.
                //if (Common.comVarUserID != "HHK" && Common.comVarUserID != "LYJ1" && Common.comVarUserID != "RKM" && Common.comVarUserDEPT != "전산팀") //&& Common.comVarUserID != "SMS"
                //{
                //    dImsiDate = DateTime.Parse(dtm_OP_Date.Text);
                //    dTodayDate = DateTime.Parse(Common.convert_8_DateTime(Common.GetSystemDate()));
                //    if (dImsiDate < dTodayDate)
                //    {
                //        XtraMessageBox.Show("Cannot to saved because Date has expired...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        return;
                //    }

                //}

                sYesNo = XtraMessageBox.Show("Would you like to Save...?   ", "[ Save ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                if (sYesNo.ToString() == "Cancel") return;
                else
                {
                    //===== 배차 신청이전 날짜 중 가장 최신의 날짜에서 마지막 배차에 도착 누적거리를 입력했는지 확인.
                    dr_Prev_Max_Nu = f_sl_cop_car_sub.get_Max_Nu_KM(sOP_Date, sCar_Reg_No);
                    if (dr_Prev_Max_Nu.HasRows)
                    {
                        dr_Prev_Max_Nu.Read();
                        sSt_Dest_Nu_Km = dr_Prev_Max_Nu["dest_nu_km"].ToString().Trim();

                    }
                    else //===== dr_Prev_Max_Nu가 없다는 뜻은 차를 뽑고 처음 쓴다는 뜻으로, 신규 차 등록시 입력한 주행 거리를 사용.
                    {
                        dr_1 = f_sl_cop_car_kind.get_Cop_Car_Kind_1(sCar_Reg_No);
                        if (dr_1.HasRows)
                        {
                            dr_1.Read();
                            sSt_Dest_Nu_Km = dr_1["car_dest_nu_km"].ToString().Trim();
                        }
                        dr_1.Close();
                    }
                    dr_Prev_Max_Nu.Close();

                    sDest_Nu_Km = txt_Dest_Nu_Km.Text.Trim();

                    f_sl_cop_car_main.update_Cop_Car_Main(sOP_Date, sCar_Reg_No, sOP_ID, sOP_Name, sDest, Common.comVarUserID, Common.comVarUserDate);
                    f_sl_cop_car_sub.save_Cop_Car_Sub(1, sOP_Date, sCar_Reg_No, sCust_ID, sCust_Name, sOP_ID, sOP_Name, sOP_Classification, sDest, sSt_Dest_Nu_Km, sDest_Nu_Km, sRemark);                    
                }
            }
            else  //====== sub가 있는경우 (update or 한 날짜에 여러번 등록 시.)
            {
                while (dr_Sub.Read())
                {
                    iMAX_SEQ = Int32.Parse(dr_Sub["seq"].ToString().Trim());

                    // 내 앞 사람의 도착 누적거리 가져오기.
                    dr_Prev_Max_Nu = f_sl_cop_car_sub.get_Max_Nu_KM(sOP_Date, sCar_Reg_No);
                    if (dr_Prev_Max_Nu.HasRows)
                    {
                        dr_Prev_Max_Nu.Read();
                        sSt_Dest_Nu_Km = dr_Prev_Max_Nu["DEST_NU_KM"].ToString().Trim(); if (sSt_Dest_Nu_Km == "") sSt_Dest_Nu_Km = "0";
                    }
                    else //===== dr_Prev_Max_Nu가 없다는 뜻은 차를 뽑고 처음 쓴다는 뜻으로, 신규 차 등록시 입력한 주행 거리를 사용.
                    {
                        dr_1 = f_sl_cop_car_kind.get_Cop_Car_Kind_1(sCar_Reg_No);
                        if (dr_1.HasRows)
                        {
                            dr_1.Read();
                            sSt_Dest_Nu_Km = dr_1["car_dest_nu_km"].ToString().Trim();
                        }
                        dr_1.Close();
                    }
                    dr_Prev_Max_Nu.Close();
                }
                dr_Sub.Close();

                //=====
                if (sSEQ == "")// save
                {
                    f_sl_cop_car_sub.save_Cop_Car_Sub((iMAX_SEQ + 1), sOP_Date, sCar_Reg_No, sCust_ID, sCust_Name, sOP_ID, sOP_Name, sOP_Classification, sDest, sSt_Dest_Nu_Km, sDest_Nu_Km, sRemark);
                }
                else // update
                {
                    iRowHandle = grd_List_View.FocusedRowHandle;
                    for (int i = 0; i < grd_List_View.DataRowCount; i++)
                    {
                        if (grd_List_View.GetRowCellValue(i, "seq").ToString().Trim() == sSEQ)
                        {
                            sWid = grd_List_View.GetRowCellValue(i, "w_id").ToString().Trim();
                        }
                    }

                    if (sWid == Common.comVarUserID)
                    {
                        if (sCust_ID == "" || sOP_ID == "" || sDest == "")
                        {
                            XtraMessageBox.Show("Please Insert Data...!   ", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }

                        //===== 업데이트 하려는 날짜가 현재로부터 10일 이전이면 업데이트 불가. 업데이트 가능 권한 별도 부여.
                        if (Common.comVarUserID != "HHK" && Common.comVarUserID != "LYJ1" && Common.comVarUserID != "RKM" && Common.comVarUserDEPT != "전산팀") 
                        {
                            DateTime d1 = DateTime.Now;
                            DateTime d2 = DateTime.Parse(sOP_Date.Substring(0, 4) + "-" + sOP_Date.Substring(4, 2) + "-" + sOP_Date.Substring(6, 2)).AddDays(10);

                            if (d1 > d2)
                            {
                                XtraMessageBox.Show("Dates older than 10 days cannot be modified. \0\0\0\0\0", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }
                        }

                        sYesNo = XtraMessageBox.Show("Would you like to Update...?   ", "[ Update ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
                        if (sYesNo.ToString() == "Cancel") return;
                        else
                        {

                            if (sSt_Dest_Nu_Km == "" || sSt_Dest_Nu_Km == "0")
                            {
                                XtraMessageBox.Show("앞사람이 도착 누적거리를 입력해야 업데이트 가능합니다...!   ", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }

                            //=== 도착 누적거리 1km 이하인경우 입력 불가.
                            if (double.Parse(sDest_Nu_Km) - double.Parse(sSt_Dest_Nu_Km) <= 1)
                            {
                                XtraMessageBox.Show("The mileage is short. Please enter again....!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                txt_Dest_Nu_Km.Focus();
                                return;
                            }

                            f_sl_cop_car_sub.update_Cop_Car_Sub(sSEQ, sOP_Date, sCar_Reg_No, sCust_ID, sCust_Name, sOP_ID, sOP_Name, sOP_Classification, sDest, sSt_Dest_Nu_Km, sDest_Nu_Km, sRemark);
                            f_sl_cop_car_main.update_Cop_Car_Main(sOP_Date, sCar_Reg_No, sOP_ID, sOP_Name, sDest, Common.comVarUserID, Common.comVarUserDate);

                            //===== 내 뒷사람한테 도착거리 출발거리로 update해주기.
                            dr_Next = f_sl_cop_car_sub.get_Cop_Car_Sub_Next(sOP_Date, sCar_Reg_No, sSEQ);
                            if (dr_Next.HasRows)
                            {
                                dr_Next.Read();
                                sNext_SEQ = dr_Next["SEQ"].ToString().Trim();
                                sNext_OP_Date = dr_Next["OP_DATE"].ToString().Trim();
                                f_sl_cop_car_sub.update_Cop_Car_Sub_Next_SEQ(sNext_SEQ, sDest_Nu_Km, sNext_OP_Date, sCar_Reg_No);
                            }
                            dr_Next.Close();
                        }
                    }
                    else
                    {
                        XtraMessageBox.Show("Not your Data...! Please select your data...  ", "[ Update ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }      
                }
            }

            Search_Sub_Grid(sOP_Date, sCar_Reg_No);
        }


        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_Delete_Click(object sender, EventArgs e)
        {
            SqlDataReader dr_Sub;
            int iRowHandle;
            string sSeq = "", sOP_Date = "", sOP_Classification = "", sCar_Reg_No = "", sWid = "";
            DialogResult sYesNo;
            DateTime dImsiDate, dTodayDate;

            iRowHandle = grd_List_View.FocusedRowHandle;

            sSeq = txt_seq.Text.Trim();
            sOP_Date = dtm_OP_Date.Text.Trim().Replace("-", "");
            sOP_Classification = cbo_Classification.Text.Trim();
            sCar_Reg_No = cbo_Car_ID.Text.Trim();
            dImsiDate = DateTime.Parse(dtm_OP_Date.Text);
            dTodayDate = DateTime.Parse(Common.convert_8_DateTime(Common.GetSystemDate()));

            if (sSeq == "")
            {
                XtraMessageBox.Show("No Items to Delete...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (Common.comVarUserID != "LYJ1" && Common.comVarUserID != "RKM" && Common.comVarUserDEPT != "전산팀")
            {
                if (dImsiDate < dTodayDate)
                {
                    XtraMessageBox.Show("Cannot to delete because Date has expired...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }

            sYesNo = XtraMessageBox.Show("Would you like to Delete...?   ", "[ Delete ]", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (sYesNo.ToString() == "Cancel") return;
            else
            {

                sWid = grd_List_View.GetRowCellValue(iRowHandle, "w_id").ToString().Trim();
                if (sWid == Common.comVarUserID)
                {
                    f_sl_cop_car_sub.delete_Cop_Car_Sub(sSeq, sOP_Date, sOP_Classification, sCar_Reg_No);
                    dr_Sub = f_sl_cop_car_sub.get_Cop_Car_Sub(sOP_Date, sOP_Date, "", sCar_Reg_No);
                    if (!dr_Sub.HasRows)
                    {
                        f_sl_cop_car_main.update_Cop_Car_Main(sOP_Date, sCar_Reg_No, "", "", "", "", "");
                    }
                    else
                    {
                        if (iRowHandle == 0)
                        {
                            dr_Sub.Read();
                            f_sl_cop_car_main.update_Cop_Car_Main(sOP_Date, sCar_Reg_No, dr_Sub["op_id"].ToString().Trim(), dr_Sub["op_name"].ToString().Trim(), "", dr_Sub["w_id"].ToString().Trim(), "");
                            //f_sl_cop_car_sub.delete_Cop_Car_Sub(sSeq, sOP_Date, sOP_Classification, sCar_Reg_No);
                        }
                    }
                    dr_Sub.Close();
                    grd_List_View.FocusedRowHandle = 0;

                    sOP_Date = dtm_OP_Date.Text.Trim().Replace("-", "");
                    sCar_Reg_No = cbo_Car_ID.Text.Trim();
                    Search_Sub_Grid(sOP_Date, sCar_Reg_No);
                }
                else
                {
                    XtraMessageBox.Show("It's not your Data...!   ", "[ Delete ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }  
            }
        }

        private void cbo_Car_ID_Properties_Leave(object sender, EventArgs e)
        {
            string sCar_Type = "", sDate;
            DateTime dt_1;

            sDate = dtm_OP_Date.Text.Trim();
            dt_1 = DateTime.Parse("2019-12-01");
            txt_Car_Type.ForeColor = Color.Black;

            sCar_Type = f_sl_cop_car_kind.get_Car_Type(cbo_Car_ID.Text.Trim());
            txt_Car_Type.Text = sCar_Type;

            cmd_Save.Enabled = true;
            cmd_Delete.Enabled = true;

            //=====
            if (cbo_Car_ID.Text.Trim() == "0941")
            {
                if (Common.comVarUserID != "LYJ1")
                {
                    cmd_Save.Enabled = false;
                    cmd_Delete.Enabled = false;
                }
            }

            //=====
            if (cbo_Car_ID.Text.Trim() == "2134")
            {
                if (Common.comVarUserID != "LYJ1" && Common.comVarUserID != "RKM" && Common.comVarUserDEPT != "전산팀")
                {
                    cmd_Save.Enabled = false;
                    cmd_Delete.Enabled = false;
                }
            }

            //=====
            if (cbo_Car_ID.Text.Trim() == "5891")
            {
                if (DateTime.Parse(sDate).CompareTo(dt_1)>0)
                {
                    cmd_Save.Enabled = false;
                    cmd_Delete.Enabled = false;
                    txt_Car_Type.Text = "매각";
                    txt_Car_Type.ForeColor = Color.Red;
                }
            }
        }

        private void cbo_Car_ID_EditValueChanged(object sender, EventArgs e)
        {
            cbo_Car_ID_Properties_Leave(null, null);
        }

        private void pop_Cust_ID_Leave(object sender, EventArgs e)
        {
            DataTable dt_1;

            if (pop_Cust_ID.Text.Trim() != "")
            {
                dt_1 = f_co_customer.get_Customer(pop_Cust_ID.Text.Trim());
                if (dt_1.Rows.Count > 0)
                {
                    if (dt_1.Rows[0]["STOP_CUST"].ToString().Trim() == "Y")
                    {
                        XtraMessageBox.Show("This customer is stop code ...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        pop_Cust_ID.Text = "";
                        dt_1.Dispose();
                        return;
                    }

                    txt_Cust_Name.Text = dt_1.Rows[0]["CUST_KNAME"].ToString().Trim();
                }
                else
                {
                    XtraMessageBox.Show("Customer Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_Cust_Name.Text = "";
                    pop_Cust_ID.Text = "";
                    pop_Cust_ID.Focus();
                }
                dt_1.Dispose();
            }
            
        }

        private void pop_OP_ID_Leave(object sender, EventArgs e)
        {
            SqlDataReader dr_1;

            if (pop_OP_ID.Text.Trim() != "")
            {
                dr_1 = f_co_user.get_USER(pop_OP_ID.Text.Trim());

                //=====
                if (dr_1.HasRows)
                {
                    while (dr_1.Read())
                    {
                        txt_OP_Name.Text = dr_1["USER_KNAME"].ToString().Trim();
                    }
                }
                else
                {
                    XtraMessageBox.Show("User Code not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                    txt_OP_Name.Text = "";
                    pop_OP_ID.Text = "";
                    pop_OP_ID.Focus();
                }
                dr_1.Close();
            }
            
        }

        private void dtm_OP_Date_EditValueChanged(object sender, EventArgs e)
        {
            DateTime dImsi, dateValue ;
            string sToday ="", sOP_Date = "";
            string sToday_Month = "", sOP_Date_Month = "";

            if (dtm_OP_Date.Text.Trim().Replace("-","").Replace("_","").Length==8)
            {
                dImsi = Convert.ToDateTime(dtm_OP_Date.Text.Trim());
                dateValue = new DateTime(dImsi.Year, dImsi.Month, dImsi.Day);
                //if (dateValue.ToString("dddd") == "토요일" || dateValue.ToString("dddd") == "일요일")
                //{
                //    XtraMessageBox.Show("주말은 선택 할 수 없습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
                //    dtm_OP_Date.Text = "";
                //}  

                Form_Clear();


                DateTime dd = DateTime.Parse("2019-12-01");

                if (dImsi.CompareTo(dd) > 0)
                {
                    if (cbo_Car_ID.Text.Trim() == "5891")
                    {
                        cmd_Save.Enabled = false;
                        cmd_Delete.Enabled = false;
                        txt_Car_Type.Text = "매각";
                        txt_Car_Type.ForeColor = Color.Red;
                    }
                }
                else
                {
                    txt_Car_Type.Text = f_sl_cop_car_kind.get_Car_Type(cbo_Car_ID.Text.Trim());
                    txt_Car_Type.ForeColor = Color.Black;
                }


                //===== 5일 지났으면 이전 달 자동 마감
                sToday = Common.GetSystemDate();
                sOP_Date = dtm_OP_Date.Text.Trim().Replace("-", "").Replace("_", "");
                sToday_Month = sToday.Substring(4, 2);
                sOP_Date_Month = sOP_Date.Substring(4, 2);

                if (int.Parse(sToday.Substring(6, 2)) > 5)
                {
                    if ((int.Parse(sToday_Month) > int.Parse(sOP_Date_Month))) //&& Common.comVarUserID != "SMS" 
                    {
                        cmd_Save.Enabled = false;
                        cmd_Delete.Enabled = false;
                    }
                    else
                    {
                        cmd_Save.Enabled = true;
                        cmd_Delete.Enabled = true;
                    }
                }



            }
        }  
    }
}