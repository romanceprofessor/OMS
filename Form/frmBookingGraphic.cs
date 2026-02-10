using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Data.SqlClient;

using DevExpress.XtraEditors;
using DevExpress.XtraCharts;
using DevExpress.XtraEditors.Repository;
using DevExpress.XtraPrinting;
using DevExpress.XtraSplashScreen;

using OMS.SQL;

namespace OMS.Form
{
    public partial class frmBookingGraphic : DevExpress.XtraEditors.XtraForm
    {
        //=====
        DataTable dt_1 = new DataTable();
        SqlDataReader dr_1;
        DataTable _tbl = new DataTable();

        public frmBookingGraphic()
        {
            //=====
            InitializeComponent();
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void frmBookingGraphic_Load(object sender, EventArgs e)
        {
            //=====
            dtm_Date1.Text = DateTime.Now.AddMonths(-3).ToString("yyyy-MM-dd");
            dtm_Date2.Text = DateTime.Now.ToString("yyyy-MM-dd");
            //=====
            cht_Sales.Series.Clear();
            cht_OP.Series.Clear();
            cht_CS.Series.Clear();
        }

        private void cmd_Search_Click(object sender, EventArgs e)
        {
            //=====
            string sDate1 = null;
            string sDate2 = null;
            string sArg_Text = null;
            string sClose_Flag = null;
            int iArg_Value = 0;

            //=====
            sDate1 = dtm_Date1.Text.Trim().Replace("-", "").Replace("_", "");
            sDate2 = dtm_Date2.Text.Trim().Replace("-", "").Replace("_", "");

            if (sDate1 == "" && sDate2 == "")
            {
                XtraMessageBox.Show("Search Booking Date not found...!   ", "[ Error ]", MessageBoxButtons.OK, MessageBoxIcon.Error);
                dtm_Date1.Focus();
                return;
            }

            //=====
            cht_Sales.Series.Clear();
            cht_OP.Series.Clear();
            cht_CS.Series.Clear();
            Application.DoEvents();

            //=====
            Cursor.Current = Cursors.WaitCursor; Application.DoEvents();
            SplashScreenManager.ShowForm(this, typeof(OMS.WaitForm1), true, true, false); Application.DoEvents();

            grd_List.DataSource = null;

            //=====
            dt_1 = f_om_booking.get_Booking(sDate1, sDate2, "DataTable");
            DataTable dt_Temp = dt_1.Copy();
            dt_1.Dispose();

            //=====
            grd_List_View.RowHeight = 10;
            grd_List.DataSource = dt_Temp;

            //===== Close Column 추가
            dt_Temp.Columns.Add("CLOSE_IMG", (typeof(Image)));
            grd_List_View.Columns["CLOSE_IMG"].ColumnEdit = new RepositoryItemPictureEdit();
            grd_List_View.Columns["CLOSE_IMG"].ColumnEdit.NullText = " ";
            grd_List_View.RowHeight = 20;
            grd_List_View.OptionsView.RowAutoHeight = false;

            for (int i = 0; i <= grd_List_View.RowCount - 1; i++)
            {
                sClose_Flag = grd_List_View.GetRowCellValue(i, grd_List_View.Columns["close_flag"]).ToString();
                if (sClose_Flag == "Y")
                    grd_List_View.SetRowCellValue(i, grd_List_View.Columns["CLOSE_IMG"], Properties.Resources.Lock_3);
            }

            grd_List_View.RefreshData();
            dt_Temp.Dispose();
            
            Application.DoEvents();

            //================================
            //===== Sales
            Series series_Sales = new Series("Series 1", ViewType.Doughnut3D);
            series_Sales.ArgumentScaleType = ScaleType.Auto;
            series_Sales.LegendText = null;
            //series_Sales.Label.Font = new Font("Vedana", 8);

            dr_1 = f_om_booking.get_Booking_Group_1(sDate1, sDate2, "FM_SALES_NAME");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sArg_Text = dr_1[0].ToString().Trim(); if (sArg_Text == "") sArg_Text = "None";
                    iArg_Value = Int32.Parse(dr_1[1].ToString());

                    series_Sales.Points.Add(new SeriesPoint(sArg_Text, iArg_Value));

                }
            }
            dr_1.Dispose();

            //((PiePointOptions)series_Sales.Label.PointOptions).PointView = PointView.Values;
            ((PiePointOptions)series_Sales.Label.PointOptions).ValueNumericOptions.Format = NumericFormat.Number;
            ((PiePointOptions)series_Sales.Label.PointOptions).Pattern = "{A}: {V}";
            ((PiePointOptions)series_Sales.Label.PointOptions).ValueNumericOptions.Precision = 1;
            ((PiePointOptions)series_Sales.Label.PointOptions).PercentOptions.ValueAsPercent = false;

            cht_Sales.Series.Add(series_Sales);
            cht_Sales.Refresh(); Application.DoEvents();

            //================================
            //===== WRITE BY 
            Series series_OP = new Series("Series 1", ViewType.Bar);
            series_OP.ArgumentScaleType = ScaleType.Auto;
            series_OP.LegendText = null;

            dr_1 = f_om_booking.get_Booking_Group_1(sDate1, sDate2, "W_ID");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sArg_Text = dr_1[0].ToString().Trim(); if (sArg_Text == "") sArg_Text = "None";
                    iArg_Value = Int32.Parse(dr_1[1].ToString());

                    series_OP.Points.Add(new SeriesPoint(sArg_Text, iArg_Value));

                }
            }
            dr_1.Close();

            //((BarSeriesView)series_OP.View).BarWidth = 0.01;
            ((BarSeriesView)series_OP.View).Shadow.Color = Color.Gray;
            ((BarSeriesView)series_OP.View).Shadow.Size = 3;
            ((BarSeriesView)series_OP.View).Shadow.Visible = true;

            cht_OP.Series.Add(series_OP);
            cht_OP.Refresh(); Application.DoEvents();

            //================================
            //===== CS
            Series series_CS = new Series("Series 1", ViewType.Pie3D);
            series_CS.ArgumentScaleType = ScaleType.Auto;
            series_CS.LegendText = null;

            dr_1 = f_om_booking.get_Booking_Group_1(sDate1, sDate2, "FM_CS_NAME");
            if (dr_1.HasRows)
            {
                while (dr_1.Read())
                {
                    //=====
                    sArg_Text = dr_1[0].ToString().Trim(); if (sArg_Text == "") sArg_Text = "None";
                    iArg_Value = Int32.Parse(dr_1[1].ToString());

                    series_CS.Points.Add(new SeriesPoint(sArg_Text, iArg_Value));

                }
            }
            dr_1.Dispose();

            ((PiePointOptions)series_CS.Label.PointOptions).PointView = PointView.Values;
            ((PiePointOptions)series_CS.Label.PointOptions).ValueNumericOptions.Format = NumericFormat.Percent;
            ((PiePointOptions)series_CS.Label.PointOptions).Pattern = "{A}: {V}";
            ((PiePointOptions)series_CS.Label.PointOptions).ValueNumericOptions.Precision = 0;
            ((PiePointOptions)series_CS.Label.PointOptions).PercentOptions.ValueAsPercent = true;

            cht_CS.Series.Add(series_CS);
            cht_CS.Refresh(); Application.DoEvents();

            //=====
            SplashScreenManager.CloseForm(false); Application.DoEvents();
            Cursor.Current = Cursors.Default;

            Application.DoEvents();
            XtraMessageBox.Show("Search Completed...!   ", "[ Search ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void grd_List_View_CustomDrawCell(object sender, DevExpress.XtraGrid.Views.Base.RowCellCustomDrawEventArgs e)
        {
            ////=====
            //string sImsi;

            //GridView View = sender as GridView;

            ////=====
            //if (e.Column.FieldName == "close_flag")
            //{
            //    sImsi = e.CellValue.ToString();

            //    //XtraMessageBox.Show(sImsi);

            //    if (sImsi == "Y")
            //        View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], Properties.Resources.Lock_4);
            //    else
            //        View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], Properties.Resources.blank);
            //}
        }

        private void grd_List_View_RowStyle(object sender, DevExpress.XtraGrid.Views.Grid.RowStyleEventArgs e)
        {
            ////=====
            //string test = null;

            ////=====
            //GridView View = sender as GridView;

            //if (e.RowHandle >= 0)
            //{
            //    if (View.GetRowCellDisplayText(e.RowHandle, View.Columns["close_flag"]) != null)
            //    {
            //        test = View.GetRowCellDisplayText(e.RowHandle, View.Columns["close_flag"]);

            //        //if (test == "Y")
            //        //    View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], Properties.Resources._23);
            //        //else
            //        //    View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], Properties.Resources._28);

            //        if (test == "Y")
            //            View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], "A");
            //        else
            //            View.SetRowCellValue(e.RowHandle, View.Columns["CLOSE_IMG"], "B");
            //    }
            //}
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            //=====
            PrintingSystem printingSystem1 = new PrintingSystem();
            DevExpress.XtraPrintingLinks.CompositeLink compositeLink = new DevExpress.XtraPrintingLinks.CompositeLink();
            compositeLink.PrintingSystem = printingSystem1;
            
            PrintableComponentLink link = new PrintableComponentLink();
            link.Component = cht_Sales;
            compositeLink.Links.Add(link);

            

            //LabelControl lab = new LabelControl();
            //link.Component = ;
            //compositeLink.Links.Add(link);
            
            

            link = new PrintableComponentLink();
            link.Component = grd_List;
            compositeLink.Links.Add(link);

            compositeLink.CreateDocument();
            printingSystem1.PageSettings.Landscape = true;
            printingSystem1.PageSettings.TopMargin = 1;
            printingSystem1.PageSettings.BottomMargin = 1;
            printingSystem1.PageSettings.LeftMargin = 1;
            printingSystem1.PageSettings.RightMargin = 1;
            printingSystem1.PageSettings.PaperKind = System.Drawing.Printing.PaperKind.A4;
            
            link.ShowPreview();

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

            if (e.Column.FieldName == "pkg_qty" || e.Column.FieldName == "g_wt" || e.Column.FieldName == "Dimension")
            {
                sTemp = e.DisplayText.Trim().Replace(",", "");
                if (sTemp != "") e.DisplayText = string.Format("{0:#,###}", double.Parse(sTemp));
            }
        }

        private void cht_Sales_DoubleClick(object sender, EventArgs e)
        {
            //=====
            cht_Sales.Visible = false; Application.DoEvents();
            if (cht_Sales.Size.Width == 438)
            {
                cht_Sales.Location = new Point(170, 60);
                cht_Sales.Size = new System.Drawing.Size(825, 525);
            }
            else
            {
                cht_Sales.Location = new Point(7, 79);
                cht_Sales.Size = new System.Drawing.Size(438, 257);
            }
            cht_Sales.BringToFront();
            cht_Sales.Visible = true; Application.DoEvents();
        }

        private void cht_OP_DoubleClick(object sender, EventArgs e)
        {
            //=====
            cht_OP.Visible = false; Application.DoEvents();
            if (cht_OP.Size.Width == 582)
            {
                cht_OP.Location = new Point(170, 60);
                cht_OP.Size = new System.Drawing.Size(825, 525);
            }
            else
            {
                cht_OP.Location = new Point(449, 79);
                cht_OP.Size = new System.Drawing.Size(582, 257);
            }
            cht_OP.BringToFront();
            cht_OP.Visible = true; Application.DoEvents();
        }

        private void cht_CS_DoubleClick(object sender, EventArgs e)
        {
            //=====
            cht_CS.Visible = false; Application.DoEvents();
            if (cht_CS.Size.Width == 310)
            {
                cht_CS.Location = new Point(170, 60);
                cht_CS.Size = new System.Drawing.Size(825, 525);
            }
            else
            {
                cht_CS.Location = new Point(1035, 79);
                cht_CS.Size = new System.Drawing.Size(310, 257);
            }
            cht_CS.BringToFront();
            cht_CS.Visible = true; Application.DoEvents();
        }
      
    }
}