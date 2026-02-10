namespace OMS.Form
{
    partial class frmBookingCaution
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
            this.labelControl1 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl49 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Close = new DevExpress.XtraEditors.SimpleButton();
            this.mom_Attention = new DevExpress.XtraEditors.MemoEdit();
            this.txt_B_REF_No = new DevExpress.XtraEditors.TextEdit();
            this.txt_CUST_Name = new DevExpress.XtraEditors.TextEdit();
            this.txt_CUST_ID = new DevExpress.XtraEditors.TextEdit();
            this.pictureEdit10 = new DevExpress.XtraEditors.PictureEdit();
            ((System.ComponentModel.ISupportInitialize)(this.mom_Attention.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_B_REF_No.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_CUST_Name.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_CUST_ID.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit10.Properties)).BeginInit();
            this.SuspendLayout();
            // 
            // labelControl1
            // 
            this.labelControl1.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl1.Appearance.Font = new System.Drawing.Font("Tahoma", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl1.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl1.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Far;
            this.labelControl1.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl1.Location = new System.Drawing.Point(59, 32);
            this.labelControl1.Name = "labelControl1";
            this.labelControl1.Size = new System.Drawing.Size(135, 20);
            this.labelControl1.TabIndex = 195;
            this.labelControl1.Text = " Customer ";
            // 
            // labelControl49
            // 
            this.labelControl49.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl49.Appearance.Font = new System.Drawing.Font("Tahoma", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl49.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl49.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Far;
            this.labelControl49.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl49.Location = new System.Drawing.Point(59, 11);
            this.labelControl49.Name = "labelControl49";
            this.labelControl49.Size = new System.Drawing.Size(135, 20);
            this.labelControl49.TabIndex = 194;
            this.labelControl49.Text = " Booking Referance No ";
            // 
            // cmd_Close
            // 
            this.cmd_Close.ButtonStyle = DevExpress.XtraEditors.Controls.BorderStyles.HotFlat;
            this.cmd_Close.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmd_Close.Location = new System.Drawing.Point(941, 419);
            this.cmd_Close.Name = "cmd_Close";
            this.cmd_Close.Size = new System.Drawing.Size(104, 23);
            this.cmd_Close.TabIndex = 193;
            this.cmd_Close.Text = "Quit";
            this.cmd_Close.Click += new System.EventHandler(this.cmd_Close_Click);
            // 
            // mom_Attention
            // 
            this.mom_Attention.Location = new System.Drawing.Point(10, 59);
            this.mom_Attention.Name = "mom_Attention";
            this.mom_Attention.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.mom_Attention.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.mom_Attention.Properties.ReadOnly = true;
            this.mom_Attention.Size = new System.Drawing.Size(1035, 354);
            this.mom_Attention.TabIndex = 0;
            // 
            // txt_B_REF_No
            // 
            this.txt_B_REF_No.EditValue = "";
            this.txt_B_REF_No.EnterMoveNextControl = true;
            this.txt_B_REF_No.Location = new System.Drawing.Point(195, 11);
            this.txt_B_REF_No.Name = "txt_B_REF_No";
            this.txt_B_REF_No.Properties.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.txt_B_REF_No.Properties.Appearance.Options.UseBackColor = true;
            this.txt_B_REF_No.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_B_REF_No.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_B_REF_No.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.txt_B_REF_No.Properties.MaxLength = 20;
            this.txt_B_REF_No.Properties.ReadOnly = true;
            this.txt_B_REF_No.Size = new System.Drawing.Size(181, 20);
            this.txt_B_REF_No.TabIndex = 191;
            // 
            // txt_CUST_Name
            // 
            this.txt_CUST_Name.EditValue = "";
            this.txt_CUST_Name.EnterMoveNextControl = true;
            this.txt_CUST_Name.Location = new System.Drawing.Point(262, 32);
            this.txt_CUST_Name.Name = "txt_CUST_Name";
            this.txt_CUST_Name.Properties.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.txt_CUST_Name.Properties.Appearance.Options.UseBackColor = true;
            this.txt_CUST_Name.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_CUST_Name.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_CUST_Name.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.txt_CUST_Name.Properties.MaxLength = 20;
            this.txt_CUST_Name.Properties.ReadOnly = true;
            this.txt_CUST_Name.Size = new System.Drawing.Size(339, 20);
            this.txt_CUST_Name.TabIndex = 190;
            // 
            // txt_CUST_ID
            // 
            this.txt_CUST_ID.EditValue = "";
            this.txt_CUST_ID.EnterMoveNextControl = true;
            this.txt_CUST_ID.Location = new System.Drawing.Point(195, 32);
            this.txt_CUST_ID.Name = "txt_CUST_ID";
            this.txt_CUST_ID.Properties.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.txt_CUST_ID.Properties.Appearance.Options.UseBackColor = true;
            this.txt_CUST_ID.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_CUST_ID.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_CUST_ID.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.txt_CUST_ID.Properties.MaxLength = 20;
            this.txt_CUST_ID.Properties.ReadOnly = true;
            this.txt_CUST_ID.Size = new System.Drawing.Size(66, 20);
            this.txt_CUST_ID.TabIndex = 189;
            // 
            // pictureEdit10
            // 
            this.pictureEdit10.EditValue = global::OMS.Properties.Resources.Caution;
            this.pictureEdit10.Location = new System.Drawing.Point(12, 12);
            this.pictureEdit10.Name = "pictureEdit10";
            this.pictureEdit10.Properties.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.pictureEdit10.Properties.Appearance.Options.UseBackColor = true;
            this.pictureEdit10.Properties.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.NoBorder;
            this.pictureEdit10.Properties.SizeMode = DevExpress.XtraEditors.Controls.PictureSizeMode.Zoom;
            this.pictureEdit10.Size = new System.Drawing.Size(45, 36);
            this.pictureEdit10.TabIndex = 196;
            // 
            // frmBookingCaution
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1056, 451);
            this.Controls.Add(this.pictureEdit10);
            this.Controls.Add(this.labelControl1);
            this.Controls.Add(this.labelControl49);
            this.Controls.Add(this.cmd_Close);
            this.Controls.Add(this.mom_Attention);
            this.Controls.Add(this.txt_B_REF_No);
            this.Controls.Add(this.txt_CUST_Name);
            this.Controls.Add(this.txt_CUST_ID);
            this.FormBorderEffect = DevExpress.XtraEditors.FormBorderEffect.Default;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmBookingCaution";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "[ Caution ]";
            ((System.ComponentModel.ISupportInitialize)(this.mom_Attention.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_B_REF_No.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_CUST_Name.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_CUST_ID.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit10.Properties)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.LabelControl labelControl1;
        private DevExpress.XtraEditors.LabelControl labelControl49;
        private DevExpress.XtraEditors.SimpleButton cmd_Close;
        public DevExpress.XtraEditors.MemoEdit mom_Attention;
        public DevExpress.XtraEditors.TextEdit txt_B_REF_No;
        public DevExpress.XtraEditors.TextEdit txt_CUST_Name;
        public DevExpress.XtraEditors.TextEdit txt_CUST_ID;
        private DevExpress.XtraEditors.PictureEdit pictureEdit10;

    }
}