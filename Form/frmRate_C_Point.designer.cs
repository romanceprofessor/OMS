namespace OMS.Form
{
    partial class frmRate_C_Point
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmRate_C_Point));
            this.panelControl1 = new DevExpress.XtraEditors.PanelControl();
            this.labelControl31 = new DevExpress.XtraEditors.LabelControl();
            this.cmd_Search = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl1 = new DevExpress.XtraEditors.LabelControl();
            this.simpleButton1 = new DevExpress.XtraEditors.SimpleButton();
            this.grd_List = new DevExpress.XtraGrid.GridControl();
            this.grd_List_View = new DevExpress.XtraGrid.Views.Grid.GridView();
            this.Cust_ID = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Liner_Name = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Seq = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Pic_Dept = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Pic_Name = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Pic_Tel = new DevExpress.XtraGrid.Columns.GridColumn();
            this.Pic_Fax = new DevExpress.XtraGrid.Columns.GridColumn();
            this.pic_Mail = new DevExpress.XtraGrid.Columns.GridColumn();
            this.pic_cell_phone = new DevExpress.XtraGrid.Columns.GridColumn();
            this.remark = new DevExpress.XtraGrid.Columns.GridColumn();
            this.cmd_Quit = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl2 = new DevExpress.XtraEditors.LabelControl();
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).BeginInit();
            this.panelControl1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List_View)).BeginInit();
            this.SuspendLayout();
            // 
            // panelControl1
            // 
            this.panelControl1.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.NoBorder;
            this.panelControl1.Controls.Add(this.labelControl2);
            this.panelControl1.Controls.Add(this.labelControl31);
            this.panelControl1.Controls.Add(this.cmd_Search);
            this.panelControl1.Controls.Add(this.labelControl1);
            this.panelControl1.Controls.Add(this.simpleButton1);
            this.panelControl1.Controls.Add(this.grd_List);
            this.panelControl1.Controls.Add(this.cmd_Quit);
            this.panelControl1.Location = new System.Drawing.Point(10, 6);
            this.panelControl1.Name = "panelControl1";
            this.panelControl1.Size = new System.Drawing.Size(1220, 760);
            this.panelControl1.TabIndex = 0;
            // 
            // labelControl31
            // 
            this.labelControl31.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl31.Appearance.Font = new System.Drawing.Font("Tahoma", 1F);
            this.labelControl31.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl31.Location = new System.Drawing.Point(175, 48);
            this.labelControl31.LookAndFeel.Style = DevExpress.LookAndFeel.LookAndFeelStyle.Office2003;
            this.labelControl31.LookAndFeel.UseDefaultLookAndFeel = false;
            this.labelControl31.Name = "labelControl31";
            this.labelControl31.Size = new System.Drawing.Size(33, 3);
            this.labelControl31.TabIndex = 322;
            this.labelControl31.Text = "TTTTTTTTTTTTT";
            // 
            // cmd_Search
            // 
            this.cmd_Search.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Search.Appearance.Options.UseFont = true;
            this.cmd_Search.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Search.Image")));
            this.cmd_Search.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Search.Location = new System.Drawing.Point(1020, 4);
            this.cmd_Search.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Search.Name = "cmd_Search";
            this.cmd_Search.Size = new System.Drawing.Size(48, 44);
            this.cmd_Search.TabIndex = 11;
            this.cmd_Search.Text = "Search";
            this.cmd_Search.Click += new System.EventHandler(this.cmd_Search_Click);
            // 
            // labelControl1
            // 
            this.labelControl1.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl1.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl1.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.labelControl1.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl1.Location = new System.Drawing.Point(9, 31);
            this.labelControl1.Name = "labelControl1";
            this.labelControl1.Size = new System.Drawing.Size(168, 20);
            this.labelControl1.TabIndex = 1;
            this.labelControl1.Text = " [ Contact Point : Liner List ]";
            // 
            // simpleButton1
            // 
            this.simpleButton1.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.simpleButton1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.simpleButton1.Appearance.Options.UseBackColor = true;
            this.simpleButton1.Appearance.Options.UseFont = true;
            this.simpleButton1.Image = ((System.Drawing.Image)(resources.GetObject("simpleButton1.Image")));
            this.simpleButton1.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.simpleButton1.Location = new System.Drawing.Point(1069, 4);
            this.simpleButton1.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.simpleButton1.Name = "simpleButton1";
            this.simpleButton1.Size = new System.Drawing.Size(93, 44);
            this.simpleButton1.TabIndex = 12;
            this.simpleButton1.Text = "Excel Download";
            this.simpleButton1.Click += new System.EventHandler(this.cmd_Excel_Download_Click);
            // 
            // grd_List
            // 
            this.grd_List.Font = new System.Drawing.Font("Tahoma", 9F);
            this.grd_List.Location = new System.Drawing.Point(9, 53);
            this.grd_List.MainView = this.grd_List_View;
            this.grd_List.Name = "grd_List";
            this.grd_List.Size = new System.Drawing.Size(1202, 703);
            this.grd_List.TabIndex = 0;
            this.grd_List.ViewCollection.AddRange(new DevExpress.XtraGrid.Views.Base.BaseView[] {
            this.grd_List_View});
            this.grd_List.DoubleClick += new System.EventHandler(this.grd_List_DoubleClick);
            // 
            // grd_List_View
            // 
            this.grd_List_View.Appearance.ColumnFilterButton.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.ColumnFilterButton.Options.UseFont = true;
            this.grd_List_View.Appearance.FilterPanel.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.FilterPanel.Options.UseFont = true;
            this.grd_List_View.Appearance.FixedLine.BackColor = System.Drawing.Color.Black;
            this.grd_List_View.Appearance.FixedLine.ForeColor = System.Drawing.Color.Black;
            this.grd_List_View.Appearance.FixedLine.Options.UseBackColor = true;
            this.grd_List_View.Appearance.FixedLine.Options.UseForeColor = true;
            this.grd_List_View.Appearance.FocusedCell.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.grd_List_View.Appearance.FocusedCell.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.grd_List_View.Appearance.FocusedCell.Options.UseBackColor = true;
            this.grd_List_View.Appearance.FocusedCell.Options.UseForeColor = true;
            this.grd_List_View.Appearance.FocusedRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.grd_List_View.Appearance.FocusedRow.ForeColor = System.Drawing.Color.White;
            this.grd_List_View.Appearance.FocusedRow.Options.UseBackColor = true;
            this.grd_List_View.Appearance.FocusedRow.Options.UseForeColor = true;
            this.grd_List_View.Appearance.GroupPanel.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.GroupPanel.Options.UseFont = true;
            this.grd_List_View.Appearance.GroupRow.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.GroupRow.Options.UseFont = true;
            this.grd_List_View.AppearancePrint.Lines.BackColor = System.Drawing.Color.Black;
            this.grd_List_View.AppearancePrint.Lines.Font = new System.Drawing.Font("Tahoma", 20F);
            this.grd_List_View.AppearancePrint.Lines.Options.UseBackColor = true;
            this.grd_List_View.AppearancePrint.Lines.Options.UseFont = true;
            this.grd_List_View.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Style3D;
            this.grd_List_View.Columns.AddRange(new DevExpress.XtraGrid.Columns.GridColumn[] {
            this.Cust_ID,
            this.Liner_Name,
            this.Seq,
            this.Pic_Dept,
            this.Pic_Name,
            this.Pic_Tel,
            this.Pic_Fax,
            this.pic_Mail,
            this.pic_cell_phone,
            this.remark});
            this.grd_List_View.FixedLineWidth = 1;
            this.grd_List_View.FocusRectStyle = DevExpress.XtraGrid.Views.Grid.DrawFocusRectStyle.None;
            this.grd_List_View.GridControl = this.grd_List;
            this.grd_List_View.HorzScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            this.grd_List_View.IndicatorWidth = 25;
            this.grd_List_View.Name = "grd_List_View";
            this.grd_List_View.OptionsNavigation.AutoFocusNewRow = true;
            this.grd_List_View.OptionsView.AllowCellMerge = true;
            this.grd_List_View.OptionsView.ColumnAutoWidth = false;
            this.grd_List_View.OptionsView.ShowAutoFilterRow = true;
            this.grd_List_View.OptionsView.ShowGroupedColumns = true;
            this.grd_List_View.OptionsView.ShowGroupPanel = false;
            this.grd_List_View.RowHeight = 21;
            this.grd_List_View.VertScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            // 
            // Cust_ID
            // 
            this.Cust_ID.AppearanceCell.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.Cust_ID.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Cust_ID.AppearanceCell.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.Cust_ID.AppearanceCell.Options.UseBackColor = true;
            this.Cust_ID.AppearanceCell.Options.UseFont = true;
            this.Cust_ID.AppearanceCell.Options.UseForeColor = true;
            this.Cust_ID.AppearanceCell.Options.UseTextOptions = true;
            this.Cust_ID.AppearanceCell.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Top;
            this.Cust_ID.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Cust_ID.AppearanceHeader.Options.UseFont = true;
            this.Cust_ID.AppearanceHeader.Options.UseTextOptions = true;
            this.Cust_ID.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Cust_ID.Caption = "Liner ID";
            this.Cust_ID.FieldName = "cust_id";
            this.Cust_ID.Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            this.Cust_ID.Image = ((System.Drawing.Image)(resources.GetObject("Cust_ID.Image")));
            this.Cust_ID.Name = "Cust_ID";
            this.Cust_ID.OptionsColumn.AllowEdit = false;
            this.Cust_ID.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.True;
            this.Cust_ID.Visible = true;
            this.Cust_ID.VisibleIndex = 0;
            this.Cust_ID.Width = 80;
            // 
            // Liner_Name
            // 
            this.Liner_Name.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Liner_Name.AppearanceCell.Options.UseFont = true;
            this.Liner_Name.AppearanceCell.Options.UseTextOptions = true;
            this.Liner_Name.AppearanceCell.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Top;
            this.Liner_Name.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Liner_Name.AppearanceHeader.Options.UseFont = true;
            this.Liner_Name.AppearanceHeader.Options.UseTextOptions = true;
            this.Liner_Name.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Liner_Name.Caption = "Liner Name";
            this.Liner_Name.FieldName = "cust_kname";
            this.Liner_Name.Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            this.Liner_Name.Image = ((System.Drawing.Image)(resources.GetObject("Liner_Name.Image")));
            this.Liner_Name.Name = "Liner_Name";
            this.Liner_Name.OptionsColumn.AllowEdit = false;
            this.Liner_Name.Visible = true;
            this.Liner_Name.VisibleIndex = 1;
            this.Liner_Name.Width = 152;
            // 
            // Seq
            // 
            this.Seq.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Seq.AppearanceCell.Options.UseFont = true;
            this.Seq.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Seq.AppearanceHeader.Options.UseFont = true;
            this.Seq.AppearanceHeader.Options.UseTextOptions = true;
            this.Seq.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Seq.Caption = "Seq";
            this.Seq.FieldName = "seq";
            this.Seq.Name = "Seq";
            this.Seq.OptionsColumn.AllowEdit = false;
            this.Seq.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            // 
            // Pic_Dept
            // 
            this.Pic_Dept.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Pic_Dept.AppearanceCell.Options.UseFont = true;
            this.Pic_Dept.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Pic_Dept.AppearanceHeader.Options.UseFont = true;
            this.Pic_Dept.AppearanceHeader.Options.UseTextOptions = true;
            this.Pic_Dept.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Pic_Dept.Caption = "PIC Dept";
            this.Pic_Dept.FieldName = "pic_dept";
            this.Pic_Dept.Image = ((System.Drawing.Image)(resources.GetObject("Pic_Dept.Image")));
            this.Pic_Dept.Name = "Pic_Dept";
            this.Pic_Dept.OptionsColumn.AllowEdit = false;
            this.Pic_Dept.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.Pic_Dept.Visible = true;
            this.Pic_Dept.VisibleIndex = 2;
            this.Pic_Dept.Width = 100;
            // 
            // Pic_Name
            // 
            this.Pic_Name.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Pic_Name.AppearanceCell.Options.UseFont = true;
            this.Pic_Name.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Pic_Name.AppearanceHeader.Options.UseFont = true;
            this.Pic_Name.AppearanceHeader.Options.UseTextOptions = true;
            this.Pic_Name.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Pic_Name.Caption = "PIC Name";
            this.Pic_Name.FieldName = "pic_name";
            this.Pic_Name.Image = ((System.Drawing.Image)(resources.GetObject("Pic_Name.Image")));
            this.Pic_Name.Name = "Pic_Name";
            this.Pic_Name.OptionsColumn.AllowEdit = false;
            this.Pic_Name.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.Pic_Name.Visible = true;
            this.Pic_Name.VisibleIndex = 3;
            this.Pic_Name.Width = 120;
            // 
            // Pic_Tel
            // 
            this.Pic_Tel.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Pic_Tel.AppearanceCell.Options.UseFont = true;
            this.Pic_Tel.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Pic_Tel.AppearanceHeader.Options.UseFont = true;
            this.Pic_Tel.AppearanceHeader.Options.UseTextOptions = true;
            this.Pic_Tel.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Pic_Tel.Caption = "TelePhone";
            this.Pic_Tel.FieldName = "pic_tel";
            this.Pic_Tel.Image = global::OMS.Properties.Resources.TelePhone;
            this.Pic_Tel.Name = "Pic_Tel";
            this.Pic_Tel.OptionsColumn.AllowEdit = false;
            this.Pic_Tel.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.Pic_Tel.Visible = true;
            this.Pic_Tel.VisibleIndex = 4;
            this.Pic_Tel.Width = 110;
            // 
            // Pic_Fax
            // 
            this.Pic_Fax.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.Pic_Fax.AppearanceCell.Options.UseFont = true;
            this.Pic_Fax.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Pic_Fax.AppearanceHeader.Options.UseFont = true;
            this.Pic_Fax.AppearanceHeader.Options.UseTextOptions = true;
            this.Pic_Fax.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.Pic_Fax.Caption = "PIC FAX";
            this.Pic_Fax.FieldName = "pic_fax";
            this.Pic_Fax.Name = "Pic_Fax";
            this.Pic_Fax.OptionsColumn.AllowEdit = false;
            this.Pic_Fax.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.Pic_Fax.Width = 80;
            // 
            // pic_Mail
            // 
            this.pic_Mail.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.pic_Mail.AppearanceCell.Options.UseFont = true;
            this.pic_Mail.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.pic_Mail.AppearanceHeader.Options.UseFont = true;
            this.pic_Mail.AppearanceHeader.Options.UseTextOptions = true;
            this.pic_Mail.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.pic_Mail.Caption = "PIC MAIL";
            this.pic_Mail.FieldName = "pic_mail";
            this.pic_Mail.Image = ((System.Drawing.Image)(resources.GetObject("pic_Mail.Image")));
            this.pic_Mail.Name = "pic_Mail";
            this.pic_Mail.OptionsColumn.AllowEdit = false;
            this.pic_Mail.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.pic_Mail.Visible = true;
            this.pic_Mail.VisibleIndex = 5;
            this.pic_Mail.Width = 180;
            // 
            // pic_cell_phone
            // 
            this.pic_cell_phone.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.pic_cell_phone.AppearanceCell.Options.UseFont = true;
            this.pic_cell_phone.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.pic_cell_phone.AppearanceHeader.Options.UseFont = true;
            this.pic_cell_phone.AppearanceHeader.Options.UseTextOptions = true;
            this.pic_cell_phone.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.pic_cell_phone.Caption = "Cell Phone";
            this.pic_cell_phone.FieldName = "pic_cell_phone";
            this.pic_cell_phone.Image = global::OMS.Properties.Resources.Cell_phone;
            this.pic_cell_phone.Name = "pic_cell_phone";
            this.pic_cell_phone.OptionsColumn.AllowEdit = false;
            this.pic_cell_phone.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.pic_cell_phone.Visible = true;
            this.pic_cell_phone.VisibleIndex = 6;
            this.pic_cell_phone.Width = 130;
            // 
            // remark
            // 
            this.remark.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.remark.AppearanceCell.Options.UseFont = true;
            this.remark.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.remark.AppearanceHeader.Options.UseFont = true;
            this.remark.AppearanceHeader.Options.UseTextOptions = true;
            this.remark.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.remark.Caption = "REMARK";
            this.remark.FieldName = "remark";
            this.remark.Image = ((System.Drawing.Image)(resources.GetObject("remark.Image")));
            this.remark.Name = "remark";
            this.remark.OptionsColumn.AllowEdit = false;
            this.remark.OptionsColumn.AllowMerge = DevExpress.Utils.DefaultBoolean.False;
            this.remark.Visible = true;
            this.remark.VisibleIndex = 7;
            this.remark.Width = 290;
            // 
            // cmd_Quit
            // 
            this.cmd_Quit.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Quit.Appearance.Options.UseFont = true;
            this.cmd_Quit.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Quit.Image")));
            this.cmd_Quit.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Quit.Location = new System.Drawing.Point(1163, 4);
            this.cmd_Quit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Quit.Name = "cmd_Quit";
            this.cmd_Quit.Size = new System.Drawing.Size(48, 44);
            this.cmd_Quit.TabIndex = 13;
            this.cmd_Quit.Text = "Quit";
            this.cmd_Quit.Click += new System.EventHandler(this.cmd_Quit_Click);
            // 
            // labelControl2
            // 
            this.labelControl2.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl2.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl2.Location = new System.Drawing.Point(228, 33);
            this.labelControl2.Name = "labelControl2";
            this.labelControl2.Size = new System.Drawing.Size(435, 15);
            this.labelControl2.TabIndex = 1058;
            this.labelControl2.Text = "[ Note ] Grid Cell 부분을 더블 클릭하시면 좀 더 자세한 정보를 확인 할 수 있습니다.";
            // 
            // frmRate_C_Point
            // 
            this.Appearance.BackColor = System.Drawing.Color.White;
            this.Appearance.Options.UseBackColor = true;
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoScroll = true;
            this.ClientSize = new System.Drawing.Size(1352, 737);
            this.Controls.Add(this.panelControl1);
            this.Name = "frmRate_C_Point";
            this.Text = "[ Contact Point ]";
            this.Load += new System.EventHandler(this.frmLinerView_Load);
            ((System.ComponentModel.ISupportInitialize)(this.panelControl1)).EndInit();
            this.panelControl1.ResumeLayout(false);
            this.panelControl1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List_View)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.PanelControl panelControl1;
        private DevExpress.XtraGrid.GridControl grd_List;
        private DevExpress.XtraGrid.Views.Grid.GridView grd_List_View;
        private DevExpress.XtraGrid.Columns.GridColumn Cust_ID;
        private DevExpress.XtraGrid.Columns.GridColumn Seq;
        private DevExpress.XtraGrid.Columns.GridColumn Pic_Dept;
        private DevExpress.XtraGrid.Columns.GridColumn Pic_Name;
        private DevExpress.XtraGrid.Columns.GridColumn Pic_Tel;
        private DevExpress.XtraGrid.Columns.GridColumn Pic_Fax;
        private DevExpress.XtraGrid.Columns.GridColumn pic_Mail;
        private DevExpress.XtraGrid.Columns.GridColumn pic_cell_phone;
        private DevExpress.XtraGrid.Columns.GridColumn remark;
        private DevExpress.XtraEditors.LabelControl labelControl1;
        private DevExpress.XtraEditors.SimpleButton cmd_Search;
        private DevExpress.XtraEditors.SimpleButton simpleButton1;
        private DevExpress.XtraEditors.SimpleButton cmd_Quit;
        private DevExpress.XtraEditors.LabelControl labelControl31;
        private DevExpress.XtraGrid.Columns.GridColumn Liner_Name;
        private DevExpress.XtraEditors.LabelControl labelControl2;
    }
}