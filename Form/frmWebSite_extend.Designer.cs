namespace OMS.Form
{
    partial class frmWebSite_extend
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
            this.SuspendLayout();
            // 
            // web_Br
            // 
            this.web_Br.Dock = System.Windows.Forms.DockStyle.Fill;
            this.web_Br.Location = new System.Drawing.Point(0, 0);
            this.web_Br.MinimumSize = new System.Drawing.Size(20, 20);
            this.web_Br.Name = "web_Br";
            this.web_Br.Size = new System.Drawing.Size(1361, 705);
            this.web_Br.TabIndex = 1;
            // 
            // frmWebSite_extend
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1361, 705);
            this.Controls.Add(this.web_Br);
            this.Name = "frmWebSite_extend";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Show;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "[ Searching Web-Site ]";
            this.WindowState = System.Windows.Forms.FormWindowState.Maximized;
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.WebBrowser web_Br;

    }
}