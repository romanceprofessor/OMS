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

    public partial class frmStatus_T_Setting : DevExpress.XtraEditors.XtraForm
    {
        public string sTime = null;

        public frmStatus_T_Setting()
        {
            InitializeComponent();
            sTime = Properties.Settings.Default.StatusTimer;

            switch (sTime)
            {
                case "60": rad_1Min.Checked = true; break;
                case "600": rad_10Min.Checked = true; break;
                case "1800": rad_30Min.Checked = true; break;
                case "3600": rad_1Hour.Checked = true; break;
            }
        }

        private void cmd_Quit_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cmd_Time_Click(object sender, EventArgs e)
        {
            //=====
            if (rad_1Min.Checked == true) sTime = "60";
            if (rad_10Min.Checked == true) sTime = "600";
            if (rad_30Min.Checked == true) sTime = "1800";
            if (rad_1Hour.Checked == true) sTime = "3600";

            Properties.Settings.Default.StatusTimer = sTime;
            XtraMessageBox.Show(" Timer Setting Completed ... ", "[ Password Change ]", MessageBoxButtons.OK, MessageBoxIcon.Information);
            this.Close();
        }
    }
}