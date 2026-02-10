namespace OMS.Form
{
    partial class frmTruck_Web_Link
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.web_Br = new System.Windows.Forms.WebBrowser();
            this.cmd_Go_ABC_Web = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // web_Br
            // 
            this.web_Br.Location = new System.Drawing.Point(8, 10);
            this.web_Br.MinimumSize = new System.Drawing.Size(20, 20);
            this.web_Br.Name = "web_Br";
            this.web_Br.Size = new System.Drawing.Size(1099, 896);
            this.web_Br.TabIndex = 1;
            // 
            // cmd_Go_ABC_Web
            // 
            this.cmd_Go_ABC_Web.Location = new System.Drawing.Point(993, 31);
            this.cmd_Go_ABC_Web.Name = "cmd_Go_ABC_Web";
            this.cmd_Go_ABC_Web.Size = new System.Drawing.Size(111, 31);
            this.cmd_Go_ABC_Web.TabIndex = 2;
            this.cmd_Go_ABC_Web.Text = "Go ABC Web";
            this.cmd_Go_ABC_Web.UseVisualStyleBackColor = true;
            this.cmd_Go_ABC_Web.Visible = false;
            this.cmd_Go_ABC_Web.Click += new System.EventHandler(this.cmd_Go_ABC_Web_Click);
            // 
            // frmTruck_Web_Link
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoScroll = true;
            this.ClientSize = new System.Drawing.Size(1120, 922);
            this.Controls.Add(this.cmd_Go_ABC_Web);
            this.Controls.Add(this.web_Br);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmTruck_Web_Link";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "frmTruck_Web_Link";
            this.Load += new System.EventHandler(this.frmTruck_Web_Link_Load);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.WebBrowser web_Br;
        public System.Windows.Forms.Button cmd_Go_ABC_Web;
    }
}