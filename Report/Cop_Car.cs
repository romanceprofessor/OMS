using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid;

namespace OMS.Report
{
    public partial class Cop_Car : DevExpress.XtraReports.UI.XtraReport
    {
        private GridControl control;

        public GridControl Grid_Control
        {
            get
            {
                return control;
            }
            set
            {
                control = value;
                grd_Control.PrintableComponent = control;
            }
        }

        public Cop_Car()
        {
            InitializeComponent();
        }


        
    }
}
