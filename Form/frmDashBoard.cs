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

namespace OMS.Form
{
    public partial class frmDashBoard : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl_1 = new DataTable();
        DataTable _tbl_2 = new DataTable();
        DataTable _tbl_3 = new DataTable();
        DataTable _tbl_4 = new DataTable();
        DataTable _tbl_5 = new DataTable();
        DataTable _tbl_6 = new DataTable();
        DataTable _tbl_7 = new DataTable();

        SqlDataReader dr_1;

        public frmDashBoard()
        {
            //=====
            InitializeComponent();

            //=====
            gridControl1.DataSource = CreateTable_1();
            gridControl2.DataSource = CreateTable_2();
            gridControl3.DataSource = CreateTable_3();
            gridControl4.DataSource = CreateTable_4();
            gridControl5.DataSource = CreateTable_5();
            gridControl6.DataSource = CreateTable_6();
            gridControl7.DataSource = CreateTable_7();
        }

        private DataTable CreateTable_1()
        {
            //=====
            _tbl_1.Columns.Add("C1", typeof(string));
            _tbl_1.Columns.Add("C2", typeof(string));
            _tbl_1.Columns.Add("C3", typeof(string));

            return _tbl_1;
        }

        private DataTable CreateTable_2()
        {
            //=====
            _tbl_2.Columns.Add("C1", typeof(string));
            _tbl_2.Columns.Add("C2", typeof(string));
            _tbl_2.Columns.Add("C3", typeof(string));

            return _tbl_2;
        }

        private DataTable CreateTable_3()
        {
            //=====
            _tbl_3.Columns.Add("C1", typeof(string));
            _tbl_3.Columns.Add("C2", typeof(string));
            _tbl_3.Columns.Add("C3", typeof(string));

            return _tbl_3;
        }

        private DataTable CreateTable_4()
        {
            //=====
            _tbl_4.Columns.Add("C1", typeof(string));
            _tbl_4.Columns.Add("C2", typeof(string));
            _tbl_4.Columns.Add("C3", typeof(string));

            return _tbl_4;
        }

        private DataTable CreateTable_5()
        {
            //=====
            _tbl_5.Columns.Add("C1", typeof(string));
            _tbl_5.Columns.Add("C2", typeof(string));
            _tbl_5.Columns.Add("C3", typeof(string));

            return _tbl_5;
        }

        private DataTable CreateTable_6()
        {
            //=====
            _tbl_6.Columns.Add("C1", typeof(string));
            _tbl_6.Columns.Add("C2", typeof(string));
            _tbl_6.Columns.Add("C3", typeof(string));

            return _tbl_6;
        }

        private DataTable CreateTable_7()
        {
            //=====
            _tbl_7.Columns.Add("C1", typeof(string));
            _tbl_7.Columns.Add("C2", typeof(string));

            return _tbl_7;
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_1.Clear(); Application.DoEvents();
            gridControl1.DataSource = _tbl_1; Application.DoEvents();

            //=====
            dr_1 = f_om_notics.get_Notics_Group("BOOKING", "N", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView1.AddNewRow();

                    iRowHandle = gridView1.GetRowHandle(gridView1.DataRowCount);

                    gridView1.SetRowCellValue(iRowHandle, gridView1.Columns["C1"], sUser_ID);
                    gridView1.SetRowCellValue(iRowHandle, gridView1.Columns["C3"], sUser_KName);
                    gridView1.SetRowCellValue(iRowHandle, gridView1.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView1.RefreshData();
        }

        private void frmDashBoard_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = DateTime.Now.ToString("yyyy-MM");
            Application.DoEvents();

            //=====
            cmd_Search_Click(null, null);
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_2.Clear(); Application.DoEvents();
            gridControl2.DataSource = _tbl_2; Application.DoEvents();

            //=====
            dr_1 = f_om_notics.get_Notics_Group("BOOKING_REPLY", "N", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView2.AddNewRow();

                    iRowHandle = gridView2.GetRowHandle(gridView2.DataRowCount);

                    gridView2.SetRowCellValue(iRowHandle, gridView2.Columns["C1"], sUser_ID);
                    gridView2.SetRowCellValue(iRowHandle, gridView2.Columns["C3"], sUser_KName);
                    gridView2.SetRowCellValue(iRowHandle, gridView2.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView2.RefreshData();
        }

        private void simpleButton3_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_3.Clear(); Application.DoEvents();
            gridControl3.DataSource = _tbl_3; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("BL NOT INPUT", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView3.AddNewRow();

                    iRowHandle = gridView3.GetRowHandle(gridView3.DataRowCount);

                    gridView3.SetRowCellValue(iRowHandle, gridView3.Columns["C1"], sUser_ID);
                    gridView3.SetRowCellValue(iRowHandle, gridView3.Columns["C3"], sUser_KName);
                    gridView3.SetRowCellValue(iRowHandle, gridView3.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView3.RefreshData();
        }

        private void simpleButton4_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_4.Clear(); Application.DoEvents();
            gridControl4.DataSource = _tbl_4; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("CS COUNT", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView4.AddNewRow();

                    iRowHandle = gridView4.GetRowHandle(gridView4.DataRowCount);

                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C1"], sUser_ID);
                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C3"], sUser_KName);
                    gridView4.SetRowCellValue(iRowHandle, gridView4.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView4.RefreshData();
        }

        private void simpleButton5_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_5.Clear(); Application.DoEvents();
            gridControl5.DataSource = _tbl_5; Application.DoEvents();

            //=====
            dr_1 = f_om_notics.get_Notics_Group("BOOKING", "Y", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView5.AddNewRow();

                    iRowHandle = gridView5.GetRowHandle(gridView5.DataRowCount);

                    gridView5.SetRowCellValue(iRowHandle, gridView5.Columns["C1"], sUser_ID);
                    gridView5.SetRowCellValue(iRowHandle, gridView5.Columns["C3"], sUser_KName);
                    gridView5.SetRowCellValue(iRowHandle, gridView5.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView5.RefreshData();
        }

        private void simpleButton6_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            string sUser_ID, sUser_KName;

            //=====
            _tbl_6.Clear(); Application.DoEvents();
            gridControl6.DataSource = _tbl_6; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("BL INPUT", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sUser_ID = dr_1[0].ToString().Trim();
                    sUser_KName = f_co_user.Get_USER_K_Name(sUser_ID).Trim();

                    //=====
                    gridView6.AddNewRow();

                    iRowHandle = gridView6.GetRowHandle(gridView6.DataRowCount);

                    gridView6.SetRowCellValue(iRowHandle, gridView6.Columns["C1"], sUser_ID);
                    gridView6.SetRowCellValue(iRowHandle, gridView6.Columns["C3"], sUser_KName);
                    gridView6.SetRowCellValue(iRowHandle, gridView6.Columns["C2"], dr_1[1].ToString());
                }
            }
            dr_1.Close();
            gridView6.RefreshData();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            simpleButton1_Click(null, null); Application.DoEvents();
            simpleButton2_Click(null, null); Application.DoEvents();
            simpleButton3_Click(null, null); Application.DoEvents();
            simpleButton4_Click(null, null); Application.DoEvents();
            simpleButton5_Click(null, null); Application.DoEvents();
            simpleButton6_Click(null, null); Application.DoEvents();
            simpleButton7_Click(null, null); Application.DoEvents();
        }

        private void simpleButton7_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            
            //=====
            _tbl_7.Clear(); Application.DoEvents();
            gridControl7.DataSource = _tbl_7; Application.DoEvents();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN OUTBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "OCEAN OUTBOUND");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], dr_1[0].ToString());
                
            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN INBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "OCEAN INBOUND");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], dr_1[0].ToString());

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("OCEAN TRIANGLE", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "OCEAN TRIANGLE");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], dr_1[0].ToString());

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("AIR OUTBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "AIR OUTBOUND");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], dr_1[0].ToString());

            }
            dr_1.Close();
            //gridView7.RefreshData();

            //=====
            dr_1 = f_om_booking.get_Booking_GROUP_Count("AIR INBOUND", dtm_Date1.Text.Replace("-", ""));

            if (dr_1.HasRows)
            {
                dr_1.Read();
                gridView7.AddNewRow();
                iRowHandle = gridView7.GetRowHandle(gridView7.DataRowCount);
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C1"], "AIR INBOUND");
                gridView7.SetRowCellValue(iRowHandle, gridView7.Columns["C2"], dr_1[0].ToString());

            }
            dr_1.Close();
            gridView7.AddNewRow();
            gridView7.RefreshData();
            Application.DoEvents();

            //=====
            
        }
    }
}