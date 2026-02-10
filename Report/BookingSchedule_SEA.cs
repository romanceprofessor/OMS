using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;

namespace OMS.Report
{
    public partial class BookingSchedule_SEA : DevExpress.XtraReports.UI.XtraReport
    {
        public BookingSchedule_SEA()
        {
            InitializeComponent();

            xr_print_date.Text = DateTime.Now.ToString().Substring(0, 10); 
        }

    }
}
