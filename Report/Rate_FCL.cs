using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid;

namespace OMS.Report
{
    public partial class Rate_FCL : DevExpress.XtraReports.UI.XtraReport
    {
        private GridControl control;
        public GridControl GridControl
        {
            get
            {
                return control;
            }
            set
            {
                control = value;
                printableComponentContainer1.PrintableComponent = control;

            }
        }

        public Rate_FCL()
        {
            InitializeComponent();
            xrLabel2.Text = DateTime.Now.ToString();
        }

    }
}
