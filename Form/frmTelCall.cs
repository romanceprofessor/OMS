using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.LookAndFeel;

using F_LOGIS_CODE.CommonA;
using F_LOGIS_CODE.SQL;
using OMS.SQL;

namespace OMS.Form
{
    public partial class frmTelCall : DevExpress.XtraEditors.XtraForm
    {
        //=====
        static public SqlConnection Conn;

        DataTable dt_1 = new DataTable();
        DataTable dt_2 = new DataTable();

        SqlDataReader dr_1;

        public frmTelCall()
        {
            //=====
            InitializeComponent();
        }

        private void frmTelCall_Load(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1275, 815);
            this.Show();
            Application.DoEvents();

            //=====
            Common.Conn = new SqlConnection(); //DB클래스의 Static멤버를 설정. 이후에 어디에서든 접근 가능.
            Common.Conn.ConnectionString = "server=203.242.219.178,8200;uid=sa;pwd=!Amanager;database=FLOGIS";
            Common.Conn.Open(); //어플리케이션이 살아 있는 동아 계속 유지 됨.
            Application.DoEvents();

            //=====
            //DefaultLookAndFeel defaultLF = new DefaultLookAndFeel();
            //defaultLF.LookAndFeel.SkinName = "Metropolis";
            //UserLookAndFeel.Default.SkinName = "Black";
            //UserLookAndFeel.Default.Style = LookAndFeelStyle.Skin;
            //UserLookAndFeel.Default.UseDefaultLookAndFeel = false;
            //defaultLF.LookAndFeel.SkinName = "Black";
            //defaultLF.LookAndFeel.UseDefaultLookAndFeel = false;
            //defaultLF.LookAndFeel.Style = LookAndFeelStyle.Skin;

            //=====
            txt_TEL_Call_No.Text = Common.comVarTEL_Call_No; 
            Application.DoEvents();

            //=====
            cmd_Search_Click(null, null);

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
           
        }

        private void grd_List_View_CustomColumnDisplayText(object sender, DevExpress.XtraGrid.Views.Base.CustomColumnDisplayTextEventArgs e)
        {
            //=====
            string sTemp = null;

            //=====
            if (e.Column.FieldName == "booking_dt" || e.Column.FieldName == "w_dt" || e.Column.FieldName == "port_1_etd" || e.Column.FieldName == "port_1_eta")
            {
                sTemp = e.DisplayText.Trim().Replace("-", "");
                if (sTemp != "") e.DisplayText = sTemp.Substring(0, 4) + "-" + sTemp.Substring(4, 2) + "-" + sTemp.Substring(6, 2);
            }

            if (e.Column.FieldName == "pkg_qty" || e.Column.FieldName == "g_wt" || e.Column.FieldName == "dimension")
            {
                sTemp = e.DisplayText.Trim();
                if (sTemp != "") e.DisplayText = string.Format("{0:#,##0.##}", double.Parse(sTemp));
            }
        }

        public string search(string sArg_CID)
        {
            //=====
            string sCUST_ID = "";            
            string cCUST_Remark = "";
            string sSalesMan = "";

            //=====
            dt_1 = f_co_cust_1.get_CUST_CID(sArg_CID);

            //dt_1 = f_om_tel_call.get_TEL_Call(sArg_CID);
            
            if (dt_1.Rows.Count == 0)
            {
                return "N";
                //XtraMessageBox.Show("고객 ID : " + txt_TEL_Call_No.Text.Trim() + " 의 전화번호가 존재하지 않습니다...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Stop);
            }
            else
            {
                //=====
                sCUST_ID = dt_1.Rows[0]["CUST_ID"].ToString().Trim();
                cCUST_Remark = dt_1.Rows[0]["PIC_NAME"].ToString().Trim();
                sSalesMan = f_co_customer.get_Sales_Man_ID(dt_1.Rows[0]["CUST_ID"].ToString().Trim());

                txt_CUST_ID.Text = sCUST_ID;
                txt_Remark.Text = cCUST_Remark;

                if (sSalesMan == "")
                {
                    dr_1 = f_om_booking.get_Booking_2(DateTime.Today.AddDays(-90).ToString("yyyyMMdd"), DateTime.Today.ToString("yyyyMMdd"), sSalesMan, "SALES", "Booking Date");

                    DataTable dt_3 = new DataTable();

                    dt_3.Clear();
                    dt_3.Load(dr_1);
                    dr_1.Close();

                    grd_List.DataSource = dt_3;

                    //=====
                    grd_List_View.Columns["booking_dt"].GroupIndex = -1;
                    grd_List_View.ClearSorting();

                    grd_List_View.Columns["booking_dt"].GroupIndex = 1;
                    grd_List_View.Columns["booking_dt"].Caption = "Customer Name : " + txt_Cust_Name.Text.Trim();
                    grd_List_View.Columns["booking_dt"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
                    Application.DoEvents();

                    grd_List_View.RefreshData();
                    grd_List_View.FocusedRowHandle = -1;
                    Application.DoEvents();
                }
                else
                {
                    //=====
                    dt_2 = f_co_customer.get_Customer(sCUST_ID);
                    if (dt_2.Rows.Count > 0)
                    {
                        //=====
                        txt_Cust_Name.Text = dt_2.Rows[0]["CUST_KNAME"].ToString();
                        tab_Page_1.Text = "[ Customer Card ] -> " + txt_Cust_Name.Text.Trim();

                        txt_Cust_EName.Text = dt_2.Rows[0]["CUST_ENAME"].ToString();
                        txt_President.Text = dt_2.Rows[0]["PRESIDENT"].ToString();
                        txt_Tel.Text = dt_2.Rows[0]["TEL"].ToString();
                        txt_FAX.Text = dt_2.Rows[0]["FAX"].ToString();
                        txt_Sales_ID.Text = dt_2.Rows[0]["SALESMAN"].ToString();
                        txt_Sales_Name.Text = dt_2.Rows[0]["SALESMAN_NM"].ToString();
                        txt_Addr_1.Text = dt_2.Rows[0]["ADDR_1"].ToString();
                        txt_Addr_2.Text = dt_2.Rows[0]["ADDR_2"].ToString();
                        txt_Addr_3.Text = dt_2.Rows[0]["ADDR_3"].ToString();
                        txt_Addr_4.Text = dt_2.Rows[0]["ADDR_4"].ToString();
                        txt_Addr_5.Text = dt_2.Rows[0]["ADDR_5"].ToString();
                        dtm_Start.Text = dt_2.Rows[0]["TRADE_DT"].ToString();
                        dtm_Close.Text = dt_2.Rows[0]["TRADE_CLOSE_DT"].ToString();
                        txt_Apply_Day.Text = dt_2.Rows[0]["APP_DAY"].ToString();
                    }
                    dt_2.Dispose();

                    //=====
                    dr_1 = f_om_booking.get_Booking_1(DateTime.Today.AddDays(-90).ToString("yyyyMMdd"), DateTime.Today.ToString("yyyyMMdd"), sCUST_ID, "CUSTOMER");

                    DataTable dt_3 = new DataTable();

                    dt_3.Clear();
                    dt_3.Load(dr_1);
                    dr_1.Close();

                    grd_List.DataSource = dt_3;

                    //=====
                    grd_List_View.Columns["booking_dt"].GroupIndex = -1;
                    grd_List_View.ClearSorting();

                    grd_List_View.Columns["booking_dt"].GroupIndex = 1;
                    grd_List_View.Columns["booking_dt"].Caption = "Customer Name : " + txt_Cust_Name.Text.Trim();
                    grd_List_View.Columns["booking_dt"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                    grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                    grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
                    Application.DoEvents();

                    grd_List_View.RefreshData();
                    grd_List_View.FocusedRowHandle = -1;
                    Application.DoEvents();
                }

                
            }
            dt_1.Dispose();
            return "Y";
        }

        private void grd_List_DoubleClick(object sender, EventArgs e)
        {
            //=====
            string sB_REF_No = null;
            string sShip_Method = "";
            string sShip_Type = "";

            //=====
            Cursor.Current = Cursors.WaitCursor;

            //=====
            int rowHandle = grd_List_View.FocusedRowHandle;
            if (rowHandle >= 0)
            {
                //=====
                sB_REF_No = grd_List_View.GetRowCellValue(rowHandle, "b_ref_no").ToString();

                sShip_Method = grd_List_View.GetRowCellValue(rowHandle, "ship_method").ToString().Trim();
                sShip_Type = grd_List_View.GetRowCellValue(rowHandle, "ship_type").ToString().Trim();

                if (sShip_Method == "S" && sShip_Type == "O")
                {
                    frmBookingInput_SO frm = new frmBookingInput_SO();

                    frm.Show();
                    frm.cmd_Save.Enabled = false;
                    frm.cmd_Copy.Enabled = false;
                    frm.cmd_Delete.Enabled = false;
                    frm.cmd_DB_Sync.Enabled = false;

                    frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                    frm.cmd_Search_Click(null, null);
                }
                else if (sShip_Method == "S" && sShip_Type == "I")
                {
                    frmBookingInput_SI frm = new frmBookingInput_SI();

                    frm.Show();
                    frm.cmd_Save.Enabled = false;
                    frm.cmd_Copy.Enabled = false;
                    frm.cmd_Delete.Enabled = false;
                    frm.cmd_DB_Sync.Enabled = false;

                    frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                    frm.cmd_Search_Click(null, null);
                }
                else if (sShip_Method == "A" && sShip_Type == "O")
                {
                    frmBookingInput_AO frm = new frmBookingInput_AO();

                    frm.Show();
                    frm.cmd_Save.Enabled = false;
                    frm.cmd_Copy.Enabled = false;
                    frm.cmd_Delete.Enabled = false;
                    frm.cmd_DB_Sync.Enabled = false;

                    frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                    frm.cmd_Search_Click(null, null);
                }
                else
                {
                    frmBookingInput frm = new frmBookingInput();

                    frm.Show();
                    frm.cmd_Save.Enabled = false;
                    frm.cmd_Copy.Enabled = false;
                    frm.cmd_Delete.Enabled = false;
                    frm.cmd_DB_Sync.Enabled = false;

                    frm.txt_B_REF_No.Text = sB_REF_No.Trim();
                    frm.cmd_Search_Click(null, null);
                }

             
            }

            //=====
            Cursor.Current = Cursors.Default;
        }

    }
}