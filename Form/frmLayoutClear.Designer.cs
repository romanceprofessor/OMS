namespace OMS.Form
{
    partial class frmLayoutClear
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmLayoutClear));
            this.panelControl1 = new DevExpress.XtraEditors.PanelControl();
            this.cmd_Close = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl2 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl1 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Operation_Status = new DevExpress.XtraEditors.SimpleButton();
            this.cmd_Booking_Search_Clear = new DevExpress.XtraEditors.SimpleButton();
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).BeginInit();
            this.panelControl1.SuspendLayout();
            this.SuspendLayout();
            // 
            // panelControl1
            // 
            this.panelControl1.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.NoBorder;
            this.panelControl1.Controls.Add(this.cmd_Close);
            this.panelControl1.Controls.Add(this.labelControl2);
            this.panelControl1.Controls.Add(this.labelControl1);
            this.panelControl1.Controls.Add(this.cmd_Operation_Status);
            this.panelControl1.Controls.Add(this.cmd_Booking_Search_Clear);
            this.panelControl1.Location = new System.Drawing.Point(8, 6);
            this.panelControl1.Name = "panelControl1";
            this.panelControl1.Size = new System.Drawing.Size(203, 130);
            this.panelControl1.TabIndex = 0;
            // 
            // cmd_Close
            // 
            this.cmd_Close.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Close.Appearance.Options.UseFont = true;
            this.cmd_Close.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Close.Image")));
            this.cmd_Close.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Close.Location = new System.Drawing.Point(76, 75);
            this.cmd_Close.Name = "cmd_Close";
            this.cmd_Close.Size = new System.Drawing.Size(50, 47);
            this.cmd_Close.TabIndex = 4;
            this.cmd_Close.Text = "Quit";
            this.cmd_Close.Click += new System.EventHandler(this.cmd_Close_Click);
            // 
            // labelControl2
            // 
            this.labelControl2.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl2.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl2.Location = new System.Drawing.Point(16, 42);
            this.labelControl2.Name = "labelControl2";
            this.labelControl2.Size = new System.Drawing.Size(89, 15);
            this.labelControl2.TabIndex = 3;
            this.labelControl2.Text = "Operation Status";
            // 
            // labelControl1
            // 
            this.labelControl1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl1.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl1.Location = new System.Drawing.Point(22, 16);
            this.labelControl1.Name = "labelControl1";
            this.labelControl1.Size = new System.Drawing.Size(83, 15);
            this.labelControl1.TabIndex = 2;
            this.labelControl1.Text = "Booking Search";
            // 
            // cmd_Operation_Status
            // 
            this.cmd_Operation_Status.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Operation_Status.Appearance.Options.UseFont = true;
            this.cmd_Operation_Status.Location = new System.Drawing.Point(109, 38);
            this.cmd_Operation_Status.Name = "cmd_Operation_Status";
            this.cmd_Operation_Status.Size = new System.Drawing.Size(75, 23);
            this.cmd_Operation_Status.TabIndex = 1;
            this.cmd_Operation_Status.Text = "Clear";
            this.cmd_Operation_Status.Click += new System.EventHandler(this.cmd_Operation_Status_Click);
            // 
            // cmd_Booking_Search_Clear
            // 
            this.cmd_Booking_Search_Clear.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Booking_Search_Clear.Appearance.Options.UseFont = true;
            this.cmd_Booking_Search_Clear.Location = new System.Drawing.Point(109, 12);
            this.cmd_Booking_Search_Clear.Name = "cmd_Booking_Search_Clear";
            this.cmd_Booking_Search_Clear.Size = new System.Drawing.Size(75, 23);
            this.cmd_Booking_Search_Clear.TabIndex = 0;
            this.cmd_Booking_Search_Clear.Text = "Clear";
            this.cmd_Booking_Search_Clear.Click += new System.EventHandler(this.cmd_Booking_Search_Clear_Click);
            // 
            // frmLayoutClear
            // 
            this.Appearance.BackColor = System.Drawing.Color.White;
            this.Appearance.Options.UseBackColor = true;
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(218, 144);
            this.Controls.Add(this.panelControl1);
            this.Name = "frmLayoutClear";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "[ Layout Clear ]";
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).EndInit();
            this.panelControl1.ResumeLayout(false);
            this.panelControl1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.PanelControl panelControl1;
        private DevExpress.XtraEditors.SimpleButton cmd_Operation_Status;
        private DevExpress.XtraEditors.SimpleButton cmd_Booking_Search_Clear;
        private DevExpress.XtraEditors.LabelControl labelControl2;
        private DevExpress.XtraEditors.LabelControl labelControl1;
        private DevExpress.XtraEditors.SimpleButton cmd_Close;
    }
}