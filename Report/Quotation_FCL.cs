using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid;
using System.Data;

namespace OMS.Report
{
    public partial class Quotation_FCL : DevExpress.XtraReports.UI.XtraReport
    {
        public Quotation_FCL(DataTable dt)
        {
            InitializeComponent();

            xr_Print_Date.Text = DateTime.Now.ToString().Substring(0, 10);
            this.DataSource = dt;
            xr_OT_Class.DataBindings.Add("Text", this.DataSource, "frt_disp_name");
            xr_OT_20FT.DataBindings.Add("Text", this.DataSource, "20ft");
            xr_OT_40FT.DataBindings.Add("Text", this.DataSource, "40ft");
            xr_OT_40HC.DataBindings.Add("Text", this.DataSource, "40hc");
            xr_OT_ETC.DataBindings.Add("Text", this.DataSource, "remark");

        }

        private void xr_2_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OT_20FT.Text == "")
                return;

            if (char.IsDigit(xr_OT_20FT.Text, 0))
                xr_OT_20FT.Text = string.Format("{0:#,###.##}", double.Parse(xr_OT_20FT.Text));
        }

        private void xr_3_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OT_40FT.Text == "")
                return;

            if (char.IsDigit(xr_OT_40FT.Text, 0))
                xr_OT_40FT.Text = string.Format("{0:#,###.##}", double.Parse(xr_OT_40FT.Text));
        }

        private void xr_OT_40HC_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OT_40HC.Text == "")
                return;

            if (char.IsDigit(xr_OT_40HC.Text, 0))
                xr_OT_40HC.Text = string.Format("{0:#,###.##}", double.Parse(xr_OT_40HC.Text));
        }

        private void xr_OF_20FT_1_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_20FT_1.Text == "")
                return;

            if (char.IsDigit(xr_OF_20FT_1.Text, 0))
                xr_OF_20FT_1.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_20FT_1.Text));
        }

        private void xr_OF_40FT_1_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_40FT_1.Text == "")
                return;

            if (char.IsDigit(xr_OF_40FT_1.Text, 0))
                xr_OF_40FT_1.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_40FT_1.Text));
        }

        private void xr_OF_40HC_1_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_40HC_1.Text == "")
                return;

            if (char.IsDigit(xr_OF_40HC_1.Text, 0))
                xr_OF_40HC_1.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_40HC_1.Text));
        }

        private void xr_OF_20FT_2_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_20FT_2.Text == "")
                return;

            if (char.IsDigit(xr_OF_20FT_2.Text, 0))
                xr_OF_20FT_2.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_20FT_2.Text));
        }

        private void xr_OF_40FT_2_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_40FT_2.Text == "")
                return;

            if (char.IsDigit(xr_OF_40FT_2.Text, 0))
                xr_OF_40FT_2.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_40FT_2.Text));
        }

        private void xr_OF_40HC_2_BeforePrint(object sender, System.Drawing.Printing.PrintEventArgs e)
        {
            if (xr_OF_40HC_2.Text == "")
                return;

            if (char.IsDigit(xr_OF_40HC_2.Text, 0))
                xr_OF_40HC_2.Text = string.Format("{0:#,###.##}", double.Parse(xr_OF_40HC_2.Text));
        }

    }
}
