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
    public partial class frmBookingTracing_Detail : DevExpress.XtraEditors.XtraForm
    {
        public frmBookingTracing_Detail()
        {
            InitializeComponent();
        }

        private void cmd_Close1_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }

        private void cmd_Go_Booking_Input_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
            
            //=====
            frmBookingInput frm = new frmBookingInput();
            //frm.MdiParent = this.MdiParent;
            frm.MdiParent = frmMain.ActiveForm;
            frm.Show();
            frm.txt_B_REF_No.Text = txt_B_REF_No.Text.Trim();
            frm.cmd_Search_Click();
            
        }

    }
}