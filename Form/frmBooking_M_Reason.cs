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

namespace OMS.Form
{
    public partial class frmBooking_M_Reason : DevExpress.XtraEditors.XtraForm
    {
        public frmBooking_M_Reason()
        {
            InitializeComponent();
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }
    }
}