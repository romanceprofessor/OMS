using System;
using System.Drawing;
using System.Collections;
using System.ComponentModel;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid;
using System.Data;

namespace OMS.Report
{
    public partial class Quotation2_FCL : DevExpress.XtraReports.UI.XtraReport
    {
        private GridControl control_OF;
        private GridControl control_PC;
        private GridControl control_LC;
        private GridControl control_OC;
        public GridControl grd_OF
        {
            get
            {
                return control_OF;
            }
            set
            {
                control_OF = value;
                printable_OF.PrintableComponent = control_OF;
            }
        }

        public GridControl grd_PC
        {
            get
            {
                return control_PC;
            }
            set
            {
                control_PC = value;
                printable_PC.PrintableComponent = control_PC;
            }
        }

        public GridControl grd_LC
        {
            get
            {
                return control_LC;
            }
            set
            {
                control_LC = value;
                printable_LC.PrintableComponent = control_LC;
            }
        }

        public GridControl grd_OC
        {
            get
            {
                return control_OC;
            }
            set
            {
                control_OC = value;
                printable_OC.PrintableComponent = control_OC;
            }
        }


        public Quotation2_FCL()
        {
            InitializeComponent();
            
        }

    }
}
