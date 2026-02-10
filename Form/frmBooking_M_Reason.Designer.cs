namespace OMS.Form
{
    partial class frmBooking_M_Reason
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
            this.mom_Reason = new DevExpress.XtraEditors.MemoEdit();
            this.labelControl49 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Close = new DevExpress.XtraEditors.SimpleButton();
            this.pictureEdit10 = new DevExpress.XtraEditors.PictureEdit();
            ((System.ComponentModel.ISupportInitialize)(this.mom_Reason.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit10.Properties)).BeginInit();
            this.SuspendLayout();
            // 
            // mom_Reason
            // 
            this.mom_Reason.Cursor = System.Windows.Forms.Cursors.Hand;
            this.mom_Reason.Location = new System.Drawing.Point(10, 41);
            this.mom_Reason.Name = "mom_Reason";
            this.mom_Reason.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.mom_Reason.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.mom_Reason.Properties.MaxLength = 100;
            this.mom_Reason.Properties.ReadOnly = true;
            this.mom_Reason.Size = new System.Drawing.Size(627, 213);
            this.mom_Reason.TabIndex = 57;
            // 
            // labelControl49
            // 
            this.labelControl49.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl49.Appearance.Font = new System.Drawing.Font("Tahoma", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl49.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl49.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl49.Location = new System.Drawing.Point(55, 13);
            this.labelControl49.Name = "labelControl49";
            this.labelControl49.Size = new System.Drawing.Size(203, 20);
            this.labelControl49.TabIndex = 58;
            this.labelControl49.Text = " [ Booking Note Reason for Editing ]";
            // 
            // cmd_Close
            // 
            this.cmd_Close.ButtonStyle = DevExpress.XtraEditors.Controls.BorderStyles.HotFlat;
            this.cmd_Close.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmd_Close.Location = new System.Drawing.Point(533, 260);
            this.cmd_Close.Name = "cmd_Close";
            this.cmd_Close.Size = new System.Drawing.Size(104, 23);
            this.cmd_Close.TabIndex = 59;
            this.cmd_Close.Text = "Quit";
            this.cmd_Close.Click += new System.EventHandler(this.cmd_Close_Click);
            // 
            // pictureEdit10
            // 
            this.pictureEdit10.EditValue = global::OMS.Properties.Resources.Paper_Pen;
            this.pictureEdit10.Location = new System.Drawing.Point(11, 5);
            this.pictureEdit10.Name = "pictureEdit10";
            this.pictureEdit10.Properties.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.pictureEdit10.Properties.Appearance.Options.UseBackColor = true;
            this.pictureEdit10.Properties.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.NoBorder;
            this.pictureEdit10.Properties.SizeMode = DevExpress.XtraEditors.Controls.PictureSizeMode.Zoom;
            this.pictureEdit10.Size = new System.Drawing.Size(45, 36);
            this.pictureEdit10.TabIndex = 76;
            // 
            // frmBooking_M_Reason
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(646, 291);
            this.Controls.Add(this.pictureEdit10);
            this.Controls.Add(this.cmd_Close);
            this.Controls.Add(this.labelControl49);
            this.Controls.Add(this.mom_Reason);
            this.FormBorderEffect = DevExpress.XtraEditors.FormBorderEffect.Default;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmBooking_M_Reason";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "[ Reason For Editing ]";
            this.TopMost = true;
            ((System.ComponentModel.ISupportInitialize)(this.mom_Reason.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit10.Properties)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.LabelControl labelControl49;
        private DevExpress.XtraEditors.SimpleButton cmd_Close;
        public DevExpress.XtraEditors.MemoEdit mom_Reason;
        private DevExpress.XtraEditors.PictureEdit pictureEdit10;
    }
}