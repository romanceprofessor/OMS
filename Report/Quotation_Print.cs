using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid;
using System.Data;

namespace OMS.Report
{
    public partial class Quotation_Print : DevExpress.XtraReports.UI.XtraReport
    {
        private GridControl control_F;
        private GridControl control_L;
        private GridControl control_O;
        public GridControl grd_F
        {
            get
            {
                return control_F;
            }
            set
            {
                control_F = value;
                printable_F.PrintableComponent = control_F;
            }
        }

        public GridControl grd_L
        {
            get
            {
                return control_L;
            }
            set
            {
                control_L = value;
                printable_L.PrintableComponent = control_L;
            }
        }

        public GridControl grd_O
        {
            get
            {
                return control_O;
            }
            set
            {
                control_O = value;
                printable_O.PrintableComponent = control_O;
            }
        }

        public Quotation_Print()
        {
            InitializeComponent();
        }

    }
}
