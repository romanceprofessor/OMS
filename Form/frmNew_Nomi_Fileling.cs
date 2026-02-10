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

using DevExpress.XtraSplashScreen;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmNew_Nomi_Fileling : DevExpress.XtraEditors.XtraForm
    {
        DataTable dt_1 = new DataTable();
        SqlDataReader dr_1;
        public frmNew_Nomi_Fileling()
        {
            InitializeComponent();
        }

        private void pop_FM_OP_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_FM_CS_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_FM_Sales_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void pop_CUST_ID_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sDate1 = null;
            string sDate2 = null;
            string sSearch_Flag = null;

            //string sCreate_Date = null;
            //string sBooking_Date = null;
            //string sPKG_QTY = null;
            //string sG_WT = null;
            //string sDIMENSION = null;
            //string sPort_1_ETD = null;
            //string sPort_1_ETA = null;
            //int rowHandle;

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            //=====
            if (sDate1 == "" && sDate2 == "")
            {
                XtraMessageBox.Show("Search Booking Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            Cursor.Current = Cursors.WaitCursor;
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            grd_List.DataSource = null;
            grd_List_View.ClearGrouping();
            //grd_List_View.Columns["booking_dt"].GroupIndex = -1; 
            Application.DoEvents();

            //=====
            if (sDate1 != "" && sDate1 != "") sSearch_Flag = "BOOKING";

            if (sSearch_Flag == "BOOKING") dr_1 = f_om_booking.get_Booking(sDate1, sDate2);

            //=====
            DataTable dt_1 = new DataTable();

            dt_1.Clear();
            dt_1.Load(dr_1);
            dr_1.Close();

            grd_List.DataSource = dt_1;

            dt_1.Dispose();

            //=====
            grd_List_View.Columns["booking_dt"].GroupIndex = -1;
            grd_List_View.ClearSorting();

            if (sSearch_Flag == "BOOKING")
            {
                grd_List_View.Columns["booking_dt"].GroupIndex = 1;
                grd_List_View.Columns["booking_dt"].Caption = "Booking Date ";
                grd_List_View.Columns["booking_dt"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                grd_List_View.Columns["b_ref_no"].SortOrder = DevExpress.Data.ColumnSortOrder.Descending;
                grd_List_View.Appearance.GroupRow.ForeColor = Color.Blue;
            }

            //=====
            grd_List_View.RefreshData();
            grd_List_View.FocusedRowHandle = -1;

            Application.DoEvents();
            //XtraMessageBox.Show("Search Completed...!   ", "[ Search ]", MessageBoxButtons.OK, MessageBoxIcon.Information);

            SplashScreenManager.CloseForm(false);
            Cursor.Current = Cursors.Default;


        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}