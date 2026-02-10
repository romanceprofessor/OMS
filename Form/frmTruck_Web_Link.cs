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
    public partial class frmTruck_Web_Link : DevExpress.XtraEditors.XtraForm
    {
        public frmTruck_Web_Link()
        {
            InitializeComponent();
        }

        private void frmTruck_Web_Link_Load(object sender, EventArgs e)
        {
            //=====
            this.Size = new System.Drawing.Size(1125, 945);
        }

        public void cmd_Go_ABC_Web_Click(object sender, EventArgs e)
        {
            //=====
            string txtURL = "http://210.180.118.87:9010/WEB_LOGIN/WEB_LOGIN_PROCESS.ASP?CMEM_ID=FORMAN&CMEM_PASS=955090&mode=login";
            
            web_Br.ScriptErrorsSuppressed = true;
            web_Br.Navigate(txtURL); Application.DoEvents();
        }
    }
}