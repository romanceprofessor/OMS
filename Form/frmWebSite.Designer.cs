namespace OMS.Form
{
    partial class frmWebSite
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmWebSite));
            this.panelControl1 = new DevExpress.XtraEditors.PanelControl();
            this.web_Br = new System.Windows.Forms.WebBrowser();
            this.lst_WebSite = new DevExpress.XtraEditors.ListBoxControl();
            this.simpleButton1 = new DevExpress.XtraEditors.SimpleButton();
            this.simpleButton2 = new DevExpress.XtraEditors.SimpleButton();
            this.cmd_Search = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl3 = new DevExpress.XtraEditors.LabelControl();
            this.txt_ID = new DevExpress.XtraEditors.TextEdit();
            this.txt_Password = new DevExpress.XtraEditors.TextEdit();
            this.cmd_Quit = new DevExpress.XtraEditors.SimpleButton();
            this.txt_URL = new DevExpress.XtraEditors.TextEdit();
            this.labelControl4 = new DevExpress.XtraEditors.LabelControl();
            this.txt_Company_ID = new DevExpress.XtraEditors.TextEdit();
            this.lbl_ID_2 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl2 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Child_View = new DevExpress.XtraEditors.SimpleButton();
            this.txt_Web_Site = new DevExpress.XtraEditors.TextEdit();
            this.labelControl5 = new DevExpress.XtraEditors.LabelControl();
            this.txt_Carr_Liner = new DevExpress.XtraEditors.TextEdit();
            this.labelControl6 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Insert = new DevExpress.XtraEditors.SimpleButton();
            this.cmd_Delete = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl75 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl76 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl1 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl7 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl8 = new DevExpress.XtraEditors.LabelControl();
            this.txt_Web_No = new DevExpress.XtraEditors.TextEdit();
            this.labelControl9 = new DevExpress.XtraEditors.LabelControl();
            this.cmdModify = new DevExpress.XtraEditors.SimpleButton();
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).BeginInit();
            this.panelControl1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.lst_WebSite)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_ID.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Password.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_URL.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Company_ID.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Web_Site.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Carr_Liner.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Web_No.Properties)).BeginInit();
            this.SuspendLayout();
            // 
            // panelControl1
            // 
            this.panelControl1.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Style3D;
            this.panelControl1.Controls.Add(this.web_Br);
            this.panelControl1.Location = new System.Drawing.Point(882, 436);
            this.panelControl1.Name = "panelControl1";
            this.panelControl1.Size = new System.Drawing.Size(545, 252);
            this.panelControl1.TabIndex = 5;
            this.panelControl1.Visible = false;
            // 
            // web_Br
            // 
            this.web_Br.Location = new System.Drawing.Point(5, 20);
            this.web_Br.MinimumSize = new System.Drawing.Size(20, 20);
            this.web_Br.Name = "web_Br";
            this.web_Br.Size = new System.Drawing.Size(398, 194);
            this.web_Br.TabIndex = 0;
            this.web_Br.DocumentCompleted += new System.Windows.Forms.WebBrowserDocumentCompletedEventHandler(this.web_Br_DocumentCompleted);
            // 
            // lst_WebSite
            // 
            this.lst_WebSite.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.lst_WebSite.Appearance.Options.UseFont = true;
            this.lst_WebSite.HorizontalScrollbar = true;
            this.lst_WebSite.Location = new System.Drawing.Point(10, 29);
            this.lst_WebSite.Name = "lst_WebSite";
            this.lst_WebSite.Size = new System.Drawing.Size(213, 725);
            this.lst_WebSite.TabIndex = 0;
            this.lst_WebSite.Click += new System.EventHandler(this.lst_WebSite_Click);
            this.lst_WebSite.DoubleClick += new System.EventHandler(this.lst_WebSite_DoubleClick);
            // 
            // simpleButton1
            // 
            this.simpleButton1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.simpleButton1.Appearance.Options.UseFont = true;
            this.simpleButton1.Image = ((System.Drawing.Image)(resources.GetObject("simpleButton1.Image")));
            this.simpleButton1.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.simpleButton1.Location = new System.Drawing.Point(1374, 226);
            this.simpleButton1.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.simpleButton1.Name = "simpleButton1";
            this.simpleButton1.Size = new System.Drawing.Size(53, 44);
            this.simpleButton1.TabIndex = 3;
            this.simpleButton1.Text = "Forward";
            this.simpleButton1.Visible = false;
            this.simpleButton1.Click += new System.EventHandler(this.simpleButton1_Click);
            // 
            // simpleButton2
            // 
            this.simpleButton2.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.simpleButton2.Appearance.Options.UseFont = true;
            this.simpleButton2.Image = ((System.Drawing.Image)(resources.GetObject("simpleButton2.Image")));
            this.simpleButton2.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.simpleButton2.Location = new System.Drawing.Point(1374, 178);
            this.simpleButton2.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.simpleButton2.Name = "simpleButton2";
            this.simpleButton2.Size = new System.Drawing.Size(53, 44);
            this.simpleButton2.TabIndex = 2;
            this.simpleButton2.Text = "Back";
            this.simpleButton2.Visible = false;
            this.simpleButton2.Click += new System.EventHandler(this.simpleButton2_Click);
            // 
            // cmd_Search
            // 
            this.cmd_Search.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Search.Appearance.Options.UseFont = true;
            this.cmd_Search.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Search.Image")));
            this.cmd_Search.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Search.Location = new System.Drawing.Point(595, 14);
            this.cmd_Search.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Search.Name = "cmd_Search";
            this.cmd_Search.Size = new System.Drawing.Size(77, 44);
            this.cmd_Search.TabIndex = 1;
            this.cmd_Search.Text = "Web Search";
            this.cmd_Search.Click += new System.EventHandler(this.cmd_Search_Click);
            // 
            // labelControl3
            // 
            this.labelControl3.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl3.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl3.Location = new System.Drawing.Point(257, 181);
            this.labelControl3.Name = "labelControl3";
            this.labelControl3.Size = new System.Drawing.Size(50, 15);
            this.labelControl3.TabIndex = 22;
            this.labelControl3.Text = "Password";
            // 
            // txt_ID
            // 
            this.txt_ID.EditValue = "";
            this.txt_ID.EnterMoveNextControl = true;
            this.txt_ID.Location = new System.Drawing.Point(311, 155);
            this.txt_ID.Name = "txt_ID";
            this.txt_ID.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_ID.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_ID.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_ID.Properties.Appearance.Options.UseBackColor = true;
            this.txt_ID.Properties.Appearance.Options.UseFont = true;
            this.txt_ID.Properties.Appearance.Options.UseForeColor = true;
            this.txt_ID.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_ID.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_ID.Properties.MaxLength = 20;
            this.txt_ID.Size = new System.Drawing.Size(182, 22);
            this.txt_ID.TabIndex = 35;
            // 
            // txt_Password
            // 
            this.txt_Password.EditValue = "";
            this.txt_Password.EnterMoveNextControl = true;
            this.txt_Password.Location = new System.Drawing.Point(311, 178);
            this.txt_Password.Name = "txt_Password";
            this.txt_Password.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_Password.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_Password.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_Password.Properties.Appearance.Options.UseBackColor = true;
            this.txt_Password.Properties.Appearance.Options.UseFont = true;
            this.txt_Password.Properties.Appearance.Options.UseForeColor = true;
            this.txt_Password.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_Password.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_Password.Properties.MaxLength = 20;
            this.txt_Password.Size = new System.Drawing.Size(182, 22);
            this.txt_Password.TabIndex = 36;
            // 
            // cmd_Quit
            // 
            this.cmd_Quit.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Quit.Appearance.Options.UseFont = true;
            this.cmd_Quit.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Quit.Image")));
            this.cmd_Quit.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Quit.Location = new System.Drawing.Point(820, 14);
            this.cmd_Quit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Quit.Name = "cmd_Quit";
            this.cmd_Quit.Size = new System.Drawing.Size(48, 44);
            this.cmd_Quit.TabIndex = 4;
            this.cmd_Quit.Text = "Quit";
            this.cmd_Quit.Click += new System.EventHandler(this.cmd_Quit_Click);
            // 
            // txt_URL
            // 
            this.txt_URL.EditValue = "";
            this.txt_URL.EnterMoveNextControl = true;
            this.txt_URL.Location = new System.Drawing.Point(311, 109);
            this.txt_URL.Name = "txt_URL";
            this.txt_URL.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_URL.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_URL.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_URL.Properties.Appearance.Options.UseBackColor = true;
            this.txt_URL.Properties.Appearance.Options.UseFont = true;
            this.txt_URL.Properties.Appearance.Options.UseForeColor = true;
            this.txt_URL.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_URL.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_URL.Properties.MaxLength = 90;
            this.txt_URL.Size = new System.Drawing.Size(557, 22);
            this.txt_URL.TabIndex = 33;
            // 
            // labelControl4
            // 
            this.labelControl4.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl4.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl4.Location = new System.Drawing.Point(286, 112);
            this.labelControl4.Name = "labelControl4";
            this.labelControl4.Size = new System.Drawing.Size(21, 15);
            this.labelControl4.TabIndex = 25;
            this.labelControl4.Text = "URL";
            // 
            // txt_Company_ID
            // 
            this.txt_Company_ID.EditValue = "";
            this.txt_Company_ID.EnterMoveNextControl = true;
            this.txt_Company_ID.Location = new System.Drawing.Point(311, 132);
            this.txt_Company_ID.Name = "txt_Company_ID";
            this.txt_Company_ID.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_Company_ID.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_Company_ID.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_Company_ID.Properties.Appearance.Options.UseBackColor = true;
            this.txt_Company_ID.Properties.Appearance.Options.UseFont = true;
            this.txt_Company_ID.Properties.Appearance.Options.UseForeColor = true;
            this.txt_Company_ID.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_Company_ID.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_Company_ID.Properties.MaxLength = 20;
            this.txt_Company_ID.Size = new System.Drawing.Size(182, 22);
            this.txt_Company_ID.TabIndex = 34;
            // 
            // lbl_ID_2
            // 
            this.lbl_ID_2.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.lbl_ID_2.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.lbl_ID_2.Location = new System.Drawing.Point(241, 135);
            this.lbl_ID_2.Name = "lbl_ID_2";
            this.lbl_ID_2.Size = new System.Drawing.Size(67, 15);
            this.lbl_ID_2.TabIndex = 27;
            this.lbl_ID_2.Text = "Company ID";
            // 
            // labelControl2
            // 
            this.labelControl2.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl2.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl2.Location = new System.Drawing.Point(295, 158);
            this.labelControl2.Name = "labelControl2";
            this.labelControl2.Size = new System.Drawing.Size(13, 15);
            this.labelControl2.TabIndex = 29;
            this.labelControl2.Text = "ID";
            // 
            // cmd_Child_View
            // 
            this.cmd_Child_View.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Child_View.Appearance.Options.UseFont = true;
            this.cmd_Child_View.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Child_View.Image")));
            this.cmd_Child_View.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Child_View.Location = new System.Drawing.Point(1374, 274);
            this.cmd_Child_View.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Child_View.Name = "cmd_Child_View";
            this.cmd_Child_View.Size = new System.Drawing.Size(53, 44);
            this.cmd_Child_View.TabIndex = 30;
            this.cmd_Child_View.Text = "Browser";
            this.cmd_Child_View.Visible = false;
            this.cmd_Child_View.Click += new System.EventHandler(this.cmd_Child_View_Click);
            // 
            // txt_Web_Site
            // 
            this.txt_Web_Site.EditValue = "";
            this.txt_Web_Site.EnterMoveNextControl = true;
            this.txt_Web_Site.Location = new System.Drawing.Point(311, 86);
            this.txt_Web_Site.Name = "txt_Web_Site";
            this.txt_Web_Site.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_Web_Site.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_Web_Site.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_Web_Site.Properties.Appearance.Options.UseBackColor = true;
            this.txt_Web_Site.Properties.Appearance.Options.UseFont = true;
            this.txt_Web_Site.Properties.Appearance.Options.UseForeColor = true;
            this.txt_Web_Site.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_Web_Site.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_Web_Site.Properties.MaxLength = 20;
            this.txt_Web_Site.Size = new System.Drawing.Size(182, 22);
            this.txt_Web_Site.TabIndex = 32;
            // 
            // labelControl5
            // 
            this.labelControl5.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl5.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl5.Location = new System.Drawing.Point(259, 89);
            this.labelControl5.Name = "labelControl5";
            this.labelControl5.Size = new System.Drawing.Size(48, 15);
            this.labelControl5.TabIndex = 31;
            this.labelControl5.Text = "Web Site";
            // 
            // txt_Carr_Liner
            // 
            this.txt_Carr_Liner.EditValue = "";
            this.txt_Carr_Liner.EnterMoveNextControl = true;
            this.txt_Carr_Liner.Location = new System.Drawing.Point(769, 86);
            this.txt_Carr_Liner.Name = "txt_Carr_Liner";
            this.txt_Carr_Liner.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_Carr_Liner.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_Carr_Liner.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(0)))));
            this.txt_Carr_Liner.Properties.Appearance.Options.UseBackColor = true;
            this.txt_Carr_Liner.Properties.Appearance.Options.UseFont = true;
            this.txt_Carr_Liner.Properties.Appearance.Options.UseForeColor = true;
            this.txt_Carr_Liner.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_Carr_Liner.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_Carr_Liner.Properties.MaxLength = 20;
            this.txt_Carr_Liner.Size = new System.Drawing.Size(99, 22);
            this.txt_Carr_Liner.TabIndex = 37;
            // 
            // labelControl6
            // 
            this.labelControl6.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl6.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl6.Location = new System.Drawing.Point(715, 89);
            this.labelControl6.Name = "labelControl6";
            this.labelControl6.Size = new System.Drawing.Size(50, 15);
            this.labelControl6.TabIndex = 33;
            this.labelControl6.Text = "Carr Liner";
            // 
            // cmd_Insert
            // 
            this.cmd_Insert.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Insert.Appearance.Options.UseFont = true;
            this.cmd_Insert.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Insert.Image")));
            this.cmd_Insert.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Insert.Location = new System.Drawing.Point(722, 14);
            this.cmd_Insert.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Insert.Name = "cmd_Insert";
            this.cmd_Insert.Size = new System.Drawing.Size(48, 44);
            this.cmd_Insert.TabIndex = 38;
            this.cmd_Insert.Text = "Insert";
            this.cmd_Insert.Click += new System.EventHandler(this.cmd_Insert_Click);
            // 
            // cmd_Delete
            // 
            this.cmd_Delete.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Delete.Appearance.Options.UseFont = true;
            this.cmd_Delete.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Delete.Image")));
            this.cmd_Delete.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Delete.Location = new System.Drawing.Point(771, 14);
            this.cmd_Delete.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Delete.Name = "cmd_Delete";
            this.cmd_Delete.Size = new System.Drawing.Size(48, 44);
            this.cmd_Delete.TabIndex = 36;
            this.cmd_Delete.Text = "Delete";
            this.cmd_Delete.Click += new System.EventHandler(this.cmd_Delete_Click);
            // 
            // labelControl75
            // 
            this.labelControl75.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl75.Appearance.Font = new System.Drawing.Font("Tahoma", 1F);
            this.labelControl75.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl75.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl75.Location = new System.Drawing.Point(151, 24);
            this.labelControl75.LookAndFeel.Style = DevExpress.LookAndFeel.LookAndFeelStyle.Office2003;
            this.labelControl75.LookAndFeel.UseDefaultLookAndFeel = false;
            this.labelControl75.Name = "labelControl75";
            this.labelControl75.Size = new System.Drawing.Size(37, 4);
            this.labelControl75.TabIndex = 1088;
            // 
            // labelControl76
            // 
            this.labelControl76.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl76.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl76.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl76.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.labelControl76.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl76.Location = new System.Drawing.Point(10, 10);
            this.labelControl76.Name = "labelControl76";
            this.labelControl76.Size = new System.Drawing.Size(141, 18);
            this.labelControl76.TabIndex = 1089;
            this.labelControl76.Text = " [ Search Web Site ]";
            // 
            // labelControl1
            // 
            this.labelControl1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl1.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl1.Location = new System.Drawing.Point(311, 208);
            this.labelControl1.Name = "labelControl1";
            this.labelControl1.Size = new System.Drawing.Size(542, 15);
            this.labelControl1.TabIndex = 1090;
            this.labelControl1.Text = "Note : List 를 더블클릭 또는 Web Search 버튼을 클릭 하시면 원하시는 Web-Site 화면으로 이동 합니다.";
            // 
            // labelControl7
            // 
            this.labelControl7.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl7.Appearance.Font = new System.Drawing.Font("Tahoma", 1F);
            this.labelControl7.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl7.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl7.Location = new System.Drawing.Point(379, 43);
            this.labelControl7.LookAndFeel.Style = DevExpress.LookAndFeel.LookAndFeelStyle.Office2003;
            this.labelControl7.LookAndFeel.UseDefaultLookAndFeel = false;
            this.labelControl7.Name = "labelControl7";
            this.labelControl7.Size = new System.Drawing.Size(37, 4);
            this.labelControl7.TabIndex = 1091;
            // 
            // labelControl8
            // 
            this.labelControl8.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl8.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl8.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl8.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.labelControl8.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl8.Location = new System.Drawing.Point(238, 29);
            this.labelControl8.Name = "labelControl8";
            this.labelControl8.Size = new System.Drawing.Size(141, 18);
            this.labelControl8.TabIndex = 1092;
            this.labelControl8.Text = " [ Web Site Information ]";
            // 
            // txt_Web_No
            // 
            this.txt_Web_No.EditValue = "";
            this.txt_Web_No.EnterMoveNextControl = true;
            this.txt_Web_No.Location = new System.Drawing.Point(311, 63);
            this.txt_Web_No.Name = "txt_Web_No";
            this.txt_Web_No.Properties.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(235)))), ((int)(((byte)(236)))), ((int)(((byte)(239)))));
            this.txt_Web_No.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.txt_Web_No.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_Web_No.Properties.Appearance.Options.UseBackColor = true;
            this.txt_Web_No.Properties.Appearance.Options.UseFont = true;
            this.txt_Web_No.Properties.Appearance.Options.UseForeColor = true;
            this.txt_Web_No.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.txt_Web_No.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_Web_No.Properties.MaxLength = 20;
            this.txt_Web_No.Size = new System.Drawing.Size(59, 22);
            this.txt_Web_No.TabIndex = 31;
            // 
            // labelControl9
            // 
            this.labelControl9.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl9.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl9.Location = new System.Drawing.Point(240, 66);
            this.labelControl9.Name = "labelControl9";
            this.labelControl9.Size = new System.Drawing.Size(67, 15);
            this.labelControl9.TabIndex = 1093;
            this.labelControl9.Text = "Web Site No";
            // 
            // cmdModify
            // 
            this.cmdModify.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmdModify.Appearance.Options.UseFont = true;
            this.cmdModify.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmdModify.Image = ((System.Drawing.Image)(resources.GetObject("cmdModify.Image")));
            this.cmdModify.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmdModify.Location = new System.Drawing.Point(673, 14);
            this.cmdModify.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmdModify.Name = "cmdModify";
            this.cmdModify.Size = new System.Drawing.Size(48, 44);
            this.cmdModify.TabIndex = 39;
            this.cmdModify.Text = "Modify";
            this.cmdModify.Click += new System.EventHandler(this.cmdModify_Click);
            // 
            // frmWebSite
            // 
            this.Appearance.BackColor = System.Drawing.Color.White;
            this.Appearance.Options.UseBackColor = true;
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoScroll = true;
            this.ClientSize = new System.Drawing.Size(1517, 724);
            this.Controls.Add(this.cmdModify);
            this.Controls.Add(this.txt_Web_No);
            this.Controls.Add(this.labelControl9);
            this.Controls.Add(this.labelControl7);
            this.Controls.Add(this.labelControl8);
            this.Controls.Add(this.labelControl1);
            this.Controls.Add(this.labelControl75);
            this.Controls.Add(this.cmd_Delete);
            this.Controls.Add(this.labelControl76);
            this.Controls.Add(this.cmd_Insert);
            this.Controls.Add(this.txt_Carr_Liner);
            this.Controls.Add(this.labelControl6);
            this.Controls.Add(this.txt_Web_Site);
            this.Controls.Add(this.labelControl5);
            this.Controls.Add(this.cmd_Child_View);
            this.Controls.Add(this.labelControl2);
            this.Controls.Add(this.txt_Company_ID);
            this.Controls.Add(this.lbl_ID_2);
            this.Controls.Add(this.txt_URL);
            this.Controls.Add(this.labelControl4);
            this.Controls.Add(this.cmd_Quit);
            this.Controls.Add(this.txt_Password);
            this.Controls.Add(this.txt_ID);
            this.Controls.Add(this.labelControl3);
            this.Controls.Add(this.simpleButton1);
            this.Controls.Add(this.simpleButton2);
            this.Controls.Add(this.lst_WebSite);
            this.Controls.Add(this.panelControl1);
            this.Controls.Add(this.cmd_Search);
            this.Name = "frmWebSite";
            this.Text = "[ Searching Web-Site ]";
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.frmWebSite_FormClosed);
            this.Load += new System.EventHandler(this.frmWebSite_Load);
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).EndInit();
            this.panelControl1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.lst_WebSite)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_ID.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Password.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_URL.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Company_ID.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Web_Site.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Carr_Liner.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_Web_No.Properties)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        public DevExpress.XtraEditors.SimpleButton cmd_Search;
        private DevExpress.XtraEditors.PanelControl panelControl1;
        public DevExpress.XtraEditors.SimpleButton simpleButton2;
        public DevExpress.XtraEditors.SimpleButton simpleButton1;
        private DevExpress.XtraEditors.LabelControl labelControl3;
        public DevExpress.XtraEditors.TextEdit txt_ID;
        public DevExpress.XtraEditors.TextEdit txt_Password;
        private DevExpress.XtraEditors.SimpleButton cmd_Quit;
        public DevExpress.XtraEditors.TextEdit txt_URL;
        private DevExpress.XtraEditors.LabelControl labelControl4;
        public DevExpress.XtraEditors.ListBoxControl lst_WebSite;
        public DevExpress.XtraEditors.TextEdit txt_Company_ID;
        private DevExpress.XtraEditors.LabelControl lbl_ID_2;
        private DevExpress.XtraEditors.LabelControl labelControl2;
        private DevExpress.XtraEditors.SimpleButton cmd_Child_View;
        private System.Windows.Forms.WebBrowser web_Br;
        public DevExpress.XtraEditors.TextEdit txt_Web_Site;
        private DevExpress.XtraEditors.LabelControl labelControl5;
        public DevExpress.XtraEditors.TextEdit txt_Carr_Liner;
        private DevExpress.XtraEditors.LabelControl labelControl6;
        private DevExpress.XtraEditors.SimpleButton cmd_Insert;
        private DevExpress.XtraEditors.SimpleButton cmd_Delete;
        private DevExpress.XtraEditors.LabelControl labelControl75;
        private DevExpress.XtraEditors.LabelControl labelControl76;
        private DevExpress.XtraEditors.LabelControl labelControl1;
        private DevExpress.XtraEditors.LabelControl labelControl7;
        private DevExpress.XtraEditors.LabelControl labelControl8;
        public DevExpress.XtraEditors.TextEdit txt_Web_No;
        private DevExpress.XtraEditors.LabelControl labelControl9;
        private DevExpress.XtraEditors.SimpleButton cmdModify;

    }
}