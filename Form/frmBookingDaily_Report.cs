using System;
using System.Data;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraSplashScreen;

using OMS.SQL;
using F_LOGIS_CODE.CommonA;

namespace OMS.Form
{
    public partial class frmBookingDaily_Report : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable _tbl = new DataTable();
        SqlDataReader dr_1;
        SqlDataReader dr_2;

        public frmBookingDaily_Report()
        {
            //=====
            InitializeComponent();

            //==== 초기화
            grd_List.DataSource = CreateTable(); 
        }

        private DataTable CreateTable()
        {
            //=====
            _tbl.Columns.Add("cust_id", typeof(string));
            _tbl.Columns.Add("cust_name", typeof(string));
            _tbl.Columns.Add("C1", typeof(string));
            _tbl.Columns.Add("C2", typeof(string));
            _tbl.Columns.Add("C3", typeof(string));
            _tbl.Columns.Add("C4", typeof(string));
            _tbl.Columns.Add("C5", typeof(string));
            _tbl.Columns.Add("C6", typeof(string));
            _tbl.Columns.Add("C7", typeof(string));
            _tbl.Columns.Add("C8", typeof(string));
            _tbl.Columns.Add("C9", typeof(string));
            _tbl.Columns.Add("C10", typeof(string));
            _tbl.Columns.Add("C11", typeof(string));
            _tbl.Columns.Add("C12", typeof(string));
            _tbl.Columns.Add("C13", typeof(string));
            _tbl.Columns.Add("C14", typeof(string));
            _tbl.Columns.Add("C15", typeof(string));
            _tbl.Columns.Add("C16", typeof(string));
            _tbl.Columns.Add("C17", typeof(string));
            _tbl.Columns.Add("C18", typeof(string));
            _tbl.Columns.Add("C19", typeof(string));
            _tbl.Columns.Add("C20", typeof(string));
            _tbl.Columns.Add("C21", typeof(string));
            _tbl.Columns.Add("C22", typeof(string));
            _tbl.Columns.Add("C23", typeof(string));
            _tbl.Columns.Add("C24", typeof(string));
            _tbl.Columns.Add("C25", typeof(string));
            _tbl.Columns.Add("C26", typeof(string));
            _tbl.Columns.Add("C27", typeof(string));
            _tbl.Columns.Add("C28", typeof(string));
            _tbl.Columns.Add("C29", typeof(string));
            _tbl.Columns.Add("C30", typeof(string));
            _tbl.Columns.Add("C31", typeof(string));
            _tbl.Columns.Add("H_Sub_Total", typeof(int));

            return _tbl;
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            int iRowHandle;
            int iD_Diff;
            int iBooking_Count_Hap;
            int[] iDay_Sub_Total_Hap = new int[34];

            string sCUST_ID = null;
            string sCUST_Name = null;
            string sBooking_Date = null;
            string sBooking_Count = null;
            string sB_Day = null;

            //=====
            if (dtm_Date1.Text.Trim() == "")
            {
                XtraMessageBox.Show("Search Booking Month not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents(); Application.DoEvents();

            lst_15.Items.Clear();
            lst_30.Items.Clear();
            lst_60.Items.Clear();
            GridClear();
            grd_List_View.Columns["H_Sub_Total"].SortOrder = DevExpress.Data.ColumnSortOrder.None;
            Application.DoEvents();

            //////for (int i = 0; i < iDay_Sub_Total_Hap.Length; i++)
            //////{ 
            //////    iDay_Sub_Total_Hap[i] = 0; 
            //////}

            //===== 고객 ID 및 이름 표시
            dr_1 = f_om_booking.get_Booking_CUST_Group(Common.convert_Short_DateTime(dtm_Date1.Text.Trim()));
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sCUST_ID = dr_1["cust_id"].ToString().Trim();
                    sCUST_Name = dr_1["cust_name"].ToString().Trim();
                    //=====
                    grd_List_View.AddNewRow();
                    iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);

                    grd_List_View.SetRowCellValue(iRowHandle, "cust_id", sCUST_ID);
                    grd_List_View.SetRowCellValue(iRowHandle, "cust_name", sCUST_Name);
                }
            }
            dr_1.Close();
            grd_List_View.RefreshData();
            Application.DoEvents();

            for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            {
                //=====
                iRowHandle = grd_List_View.GetRowHandle(i);
                sCUST_ID = grd_List_View.GetRowCellValue(iRowHandle, grd_List_View.Columns[0]).ToString();
                iBooking_Count_Hap = 0;

                dr_2 = f_om_booking.get_Booking_CUST_Date_Count(sCUST_ID, Common.convert_Short_DateTime(dtm_Date1.Text.Trim()));
                if (dr_2.HasRows)
                {
                    while (dr_2.Read())
                    {
                        sBooking_Date = dr_2[0].ToString().Trim();
                        sBooking_Count = dr_2[1].ToString().Trim();
                        sB_Day = sBooking_Date.Substring(6, 2);
                        Application.DoEvents();

                        grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[Int32.Parse(sB_Day) + 1], sBooking_Count);
                        Application.DoEvents();

                        iBooking_Count_Hap += int.Parse(sBooking_Count);
                    }
                }
                dr_2.Close();
                grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns["H_Sub_Total"], iBooking_Count_Hap.ToString());
            }
            grd_List_View.RefreshData();
            Application.DoEvents();

            //===== 고객 Sub Total Sort
            grd_List_View.Columns["H_Sub_Total"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
            grd_List_View.RefreshData();
            Application.DoEvents();

            ////////===== 날짜별로 합계 내기
            //////for (int i = 0; i <= grd_List_View.DataRowCount - 1; i++)
            //////{
            //////    //=====
            //////    for (int j = 1; j <= 32; j++)
            //////    {
            //////        sBooking_Count = grd_List_View.GetRowCellValue(i, grd_List_View.Columns[j + 1]).ToString();
            //////        if (sBooking_Count == "") sBooking_Count = "0";
            //////        iDay_Sub_Total_Hap[j] += int.Parse(sBooking_Count);
            //////    }
            //////}
            //////grd_List_View.AddNewRow();
            //////iRowHandle = grd_List_View.GetRowHandle(grd_List_View.DataRowCount);
            //////for (int i = 1; i <= 32; i++)
            //////{
            //////    iCNT += 1;
            //////    grd_List_View.SetRowCellValue(iRowHandle, grd_List_View.Columns[iCNT + 1], iDay_Sub_Total_Hap[iCNT].ToString());
            //////}

            //===== 15, 30, 60 동안 Booking 안한 화주
            dr_1 = f_om_booking.get_Booking_CUST_Booking_DT();
            if (dr_1.HasRows)
            {
                while(dr_1.Read())
                {
                    //=====
                    sCUST_ID = dr_1["cust_id"].ToString().Trim();
                    sCUST_Name = dr_1["cust_name"].ToString().Trim();
                    iD_Diff = Int32.Parse(dr_1["d_diff"].ToString());

                    if (iD_Diff >= 16 && iD_Diff <= 29)
                        lst_15.Items.Insert(0, sCUST_ID + " : " + sCUST_Name + " (" + "-" + iD_Diff.ToString() + " Day)");

                    if (iD_Diff >= 30 && iD_Diff <= 59)
                        lst_30.Items.Insert(0, sCUST_ID + " : " + sCUST_Name + " (" + "-" + iD_Diff.ToString() + " Day)");

                    if (iD_Diff >= 60)
                        lst_60.Items.Insert(0, sCUST_ID + " : " + sCUST_Name + " (" + "-" + iD_Diff.ToString() + " Day)");
                }
            }
            dr_1.Close();

            //=====
            SplashScreenManager.CloseForm(false); Application.DoEvents();
            Cursor.Current = Cursors.Default;
        }

        private void GridClear()
        {
            //=====
            _tbl.Clear();
            grd_List.DataSource = null;
            grd_List.DataSource = _tbl;
        }

        private void frmBookingDaily_Report_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = DateTime.Now.ToString("yyyy-MM");
        }

        private void grd_List_View_CustomDrawRowIndicator(object sender, DevExpress.XtraGrid.Views.Grid.RowIndicatorCustomDrawEventArgs e)
        {
            //=====
            if (sender == null || grd_List_View.RowCount <= 0) return;

            if (e.Info.IsRowIndicator)
            {
                e.Info.DisplayText = (e.RowHandle + 1).ToString();
            } 
        }
    }
}