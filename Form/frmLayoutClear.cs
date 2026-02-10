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
using Microsoft.Win32;

namespace OMS.Form
{
    public partial class frmLayoutClear : DevExpress.XtraEditors.XtraForm
    {
        public frmLayoutClear()
        {
            InitializeComponent();
        }

        private void cmd_Booking_Search_Clear_Click(object sender, EventArgs e)
        {
            Registry.CurrentUser.DeleteSubKeyTree(@"DevExpress\\XtraGrid\\Layouts\\BookingSearch");
            XtraMessageBox.Show(" Booking Search 레이아웃이 초기화 되었습니다.  ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            cmd_Booking_Search_Clear.Enabled = false;
        }

        private void cmd_Operation_Status_Click(object sender, EventArgs e)
        {
            Registry.CurrentUser.DeleteSubKeyTree(@"DevExpress\\XtraGrid\\Layouts\\BookingStatus");
            XtraMessageBox.Show(" Booking Status 레이아웃이 초기화 되었습니다.  ", "[ Information ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            cmd_Operation_Status.Enabled = false;
        }

        private void cmd_Close_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}