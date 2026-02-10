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
    public partial class frmCop_CAR_Arrange : DevExpress.XtraEditors.XtraForm
    {
        public frmCop_CAR_Arrange()
        {
            InitializeComponent();
        }

        private void cbo_Ship_Method_Properties_Closed(object sender, DevExpress.XtraEditors.Controls.ClosedEventArgs e)
        {

        }

        private void pop_Cust_Properties_Popup(object sender, EventArgs e)
        {

        }

        private void mem_Desc_Properties_EditValueChanged(object sender, EventArgs e)
        {

        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            //=====
            this.Close();
        }
    }
}