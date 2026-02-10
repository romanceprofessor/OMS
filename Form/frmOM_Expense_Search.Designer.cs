namespace OMS.Form
{
    partial class frmOM_Expense_Search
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmOM_Expense_Search));
            DevExpress.XtraGrid.GridLevelNode gridLevelNode1 = new DevExpress.XtraGrid.GridLevelNode();
            this.cmd_Search = new DevExpress.XtraEditors.SimpleButton();
            this.cmd_Quit = new DevExpress.XtraEditors.SimpleButton();
            this.pictureEdit1 = new DevExpress.XtraEditors.PictureEdit();
            this.labelControl1 = new DevExpress.XtraEditors.LabelControl();
            this.labelControl3 = new DevExpress.XtraEditors.LabelControl();
            this.dtm_Date1 = new DevExpress.XtraEditors.DateEdit();
            this.labelControl2 = new DevExpress.XtraEditors.LabelControl();
            this.dtm_Date2 = new DevExpress.XtraEditors.DateEdit();
            this.labelControl17 = new DevExpress.XtraEditors.LabelControl();
            this.grd_List = new DevExpress.XtraGrid.GridControl();
            this.grd_List_View = new DevExpress.XtraGrid.Views.Grid.GridView();
            this.gridColumn5 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn6 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn17 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn18 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn4 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.amount = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn19 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn2 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn3 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.repositoryItemPictureEdit5 = new DevExpress.XtraEditors.Repository.RepositoryItemPictureEdit();
            this.repositoryItemMemoEdit5 = new DevExpress.XtraEditors.Repository.RepositoryItemMemoEdit();
            this.repositoryItemCheckEdit5 = new DevExpress.XtraEditors.Repository.RepositoryItemCheckEdit();
            this.labelControl16 = new DevExpress.XtraEditors.LabelControl();
            this.pop_FM_ID = new DevExpress.XtraEditors.PopupContainerEdit();
            this.labelControl28 = new DevExpress.XtraEditors.LabelControl();
            this.txt_FM_Name = new DevExpress.XtraEditors.TextEdit();
            this.pop_Help1 = new DevExpress.XtraEditors.PopupContainerControl();
            this.lbl_Title = new DevExpress.XtraEditors.LabelControl();
            this.labelControl57 = new DevExpress.XtraEditors.LabelControl();
            this.grd_Help1 = new DevExpress.XtraGrid.GridControl();
            this.grd_Help1_View = new DevExpress.XtraGrid.Views.Grid.GridView();
            this.col_CODE1 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.gridColumn49 = new DevExpress.XtraGrid.Columns.GridColumn();
            this.cmd_Close1 = new DevExpress.XtraEditors.SimpleButton();
            this.txt_DESC = new DevExpress.XtraEditors.TextEdit();
            this.cmd_Make_Expense = new DevExpress.XtraEditors.SimpleButton();
            this.labelControl4 = new DevExpress.XtraEditors.LabelControl();
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit1.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date1.Properties.CalendarTimeProperties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date1.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date2.Properties.CalendarTimeProperties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date2.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List_View)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemPictureEdit5)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemMemoEdit5)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemCheckEdit5)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pop_FM_ID.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_FM_Name.Properties)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pop_Help1)).BeginInit();
            this.pop_Help1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grd_Help1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_Help1_View)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_DESC.Properties)).BeginInit();
            this.SuspendLayout();
            // 
            // cmd_Search
            // 
            this.cmd_Search.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.cmd_Search.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmd_Search.Appearance.Options.UseBackColor = true;
            this.cmd_Search.Appearance.Options.UseFont = true;
            this.cmd_Search.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmd_Search.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Search.Image")));
            this.cmd_Search.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Search.Location = new System.Drawing.Point(875, 11);
            this.cmd_Search.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Search.Name = "cmd_Search";
            this.cmd_Search.Size = new System.Drawing.Size(72, 44);
            this.cmd_Search.TabIndex = 4;
            this.cmd_Search.Text = "Search";
            this.cmd_Search.Click += new System.EventHandler(this.cmd_Search_Click);
            // 
            // cmd_Quit
            // 
            this.cmd_Quit.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.cmd_Quit.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmd_Quit.Appearance.Options.UseBackColor = true;
            this.cmd_Quit.Appearance.Options.UseFont = true;
            this.cmd_Quit.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmd_Quit.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Quit.Image")));
            this.cmd_Quit.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Quit.Location = new System.Drawing.Point(1037, 11);
            this.cmd_Quit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Quit.Name = "cmd_Quit";
            this.cmd_Quit.Size = new System.Drawing.Size(70, 44);
            this.cmd_Quit.TabIndex = 6;
            this.cmd_Quit.Text = "Quit";
            this.cmd_Quit.Click += new System.EventHandler(this.cmd_Quit_Click);
            // 
            // pictureEdit1
            // 
            this.pictureEdit1.EditValue = ((object)(resources.GetObject("pictureEdit1.EditValue")));
            this.pictureEdit1.Location = new System.Drawing.Point(10, 10);
            this.pictureEdit1.Name = "pictureEdit1";
            this.pictureEdit1.Properties.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.pictureEdit1.Properties.Appearance.Options.UseBackColor = true;
            this.pictureEdit1.Properties.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.NoBorder;
            this.pictureEdit1.Properties.SizeMode = DevExpress.XtraEditors.Controls.PictureSizeMode.Zoom;
            this.pictureEdit1.Size = new System.Drawing.Size(32, 32);
            this.pictureEdit1.TabIndex = 1217;
            // 
            // labelControl1
            // 
            this.labelControl1.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl1.Appearance.Font = new System.Drawing.Font("Tahoma", 1F);
            this.labelControl1.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl1.Location = new System.Drawing.Point(33, 23);
            this.labelControl1.LookAndFeel.Style = DevExpress.LookAndFeel.LookAndFeelStyle.Office2003;
            this.labelControl1.LookAndFeel.UseDefaultLookAndFeel = false;
            this.labelControl1.Name = "labelControl1";
            this.labelControl1.Size = new System.Drawing.Size(840, 6);
            this.labelControl1.TabIndex = 0;
            // 
            // labelControl3
            // 
            this.labelControl3.Appearance.BackColor = System.Drawing.Color.White;
            this.labelControl3.Appearance.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl3.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl3.Location = new System.Drawing.Point(41, 45);
            this.labelControl3.Name = "labelControl3";
            this.labelControl3.Size = new System.Drawing.Size(31, 15);
            this.labelControl3.TabIndex = 1225;
            this.labelControl3.Text = "일시 :";
            // 
            // dtm_Date1
            // 
            this.dtm_Date1.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtm_Date1.EditValue = null;
            this.dtm_Date1.EnterMoveNextControl = true;
            this.dtm_Date1.Location = new System.Drawing.Point(76, 42);
            this.dtm_Date1.Name = "dtm_Date1";
            this.dtm_Date1.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.dtm_Date1.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date1.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.dtm_Date1.Properties.Appearance.Options.UseBackColor = true;
            this.dtm_Date1.Properties.Appearance.Options.UseFont = true;
            this.dtm_Date1.Properties.Appearance.Options.UseForeColor = true;
            this.dtm_Date1.Properties.AppearanceDropDown.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date1.Properties.AppearanceDropDown.Options.UseFont = true;
            this.dtm_Date1.Properties.AppearanceDropDownHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date1.Properties.AppearanceDropDownHeader.Options.UseFont = true;
            this.dtm_Date1.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.dtm_Date1.Properties.AppearanceFocused.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(64)))), ((int)(((byte)(64)))), ((int)(((byte)(64)))));
            this.dtm_Date1.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.dtm_Date1.Properties.AppearanceFocused.Options.UseForeColor = true;
            this.dtm_Date1.Properties.Buttons.AddRange(new DevExpress.XtraEditors.Controls.EditorButton[] {
            new DevExpress.XtraEditors.Controls.EditorButton(DevExpress.XtraEditors.Controls.ButtonPredefines.Combo)});
            this.dtm_Date1.Properties.CalendarTimeProperties.Buttons.AddRange(new DevExpress.XtraEditors.Controls.EditorButton[] {
            new DevExpress.XtraEditors.Controls.EditorButton(DevExpress.XtraEditors.Controls.ButtonPredefines.Combo)});
            this.dtm_Date1.Properties.CalendarTimeProperties.CloseUpKey = new DevExpress.Utils.KeyShortcut(System.Windows.Forms.Keys.F4);
            this.dtm_Date1.Properties.CalendarTimeProperties.PopupBorderStyle = DevExpress.XtraEditors.Controls.PopupBorderStyles.Default;
            this.dtm_Date1.Properties.CalendarView = DevExpress.XtraEditors.Repository.CalendarView.Classic;
            this.dtm_Date1.Properties.CloseUpKey = new DevExpress.Utils.KeyShortcut(System.Windows.Forms.Keys.F1);
            this.dtm_Date1.Properties.Mask.EditMask = "0000-00-00";
            this.dtm_Date1.Properties.Mask.MaskType = DevExpress.XtraEditors.Mask.MaskType.Simple;
            this.dtm_Date1.Properties.Mask.UseMaskAsDisplayFormat = true;
            this.dtm_Date1.Properties.VistaDisplayMode = DevExpress.Utils.DefaultBoolean.False;
            this.dtm_Date1.Size = new System.Drawing.Size(95, 22);
            this.dtm_Date1.TabIndex = 1;
            this.dtm_Date1.Leave += new System.EventHandler(this.dtm_Date1_Leave);
            // 
            // labelControl2
            // 
            this.labelControl2.Appearance.BackColor = System.Drawing.Color.White;
            this.labelControl2.Appearance.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.999999F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl2.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl2.Location = new System.Drawing.Point(177, 46);
            this.labelControl2.Name = "labelControl2";
            this.labelControl2.Size = new System.Drawing.Size(6, 15);
            this.labelControl2.TabIndex = 1226;
            this.labelControl2.Text = "-";
            // 
            // dtm_Date2
            // 
            this.dtm_Date2.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtm_Date2.EditValue = null;
            this.dtm_Date2.EnterMoveNextControl = true;
            this.dtm_Date2.Location = new System.Drawing.Point(187, 43);
            this.dtm_Date2.Name = "dtm_Date2";
            this.dtm_Date2.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.dtm_Date2.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date2.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.dtm_Date2.Properties.Appearance.Options.UseBackColor = true;
            this.dtm_Date2.Properties.Appearance.Options.UseFont = true;
            this.dtm_Date2.Properties.Appearance.Options.UseForeColor = true;
            this.dtm_Date2.Properties.AppearanceDropDown.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date2.Properties.AppearanceDropDown.Options.UseFont = true;
            this.dtm_Date2.Properties.AppearanceDropDownHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtm_Date2.Properties.AppearanceDropDownHeader.Options.UseFont = true;
            this.dtm_Date2.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.dtm_Date2.Properties.AppearanceFocused.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(64)))), ((int)(((byte)(64)))), ((int)(((byte)(64)))));
            this.dtm_Date2.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.dtm_Date2.Properties.AppearanceFocused.Options.UseForeColor = true;
            this.dtm_Date2.Properties.Buttons.AddRange(new DevExpress.XtraEditors.Controls.EditorButton[] {
            new DevExpress.XtraEditors.Controls.EditorButton(DevExpress.XtraEditors.Controls.ButtonPredefines.Combo)});
            this.dtm_Date2.Properties.CalendarTimeProperties.Buttons.AddRange(new DevExpress.XtraEditors.Controls.EditorButton[] {
            new DevExpress.XtraEditors.Controls.EditorButton(DevExpress.XtraEditors.Controls.ButtonPredefines.Combo)});
            this.dtm_Date2.Properties.CalendarTimeProperties.CloseUpKey = new DevExpress.Utils.KeyShortcut(System.Windows.Forms.Keys.F4);
            this.dtm_Date2.Properties.CalendarTimeProperties.PopupBorderStyle = DevExpress.XtraEditors.Controls.PopupBorderStyles.Default;
            this.dtm_Date2.Properties.CalendarView = DevExpress.XtraEditors.Repository.CalendarView.Classic;
            this.dtm_Date2.Properties.CloseUpKey = new DevExpress.Utils.KeyShortcut(System.Windows.Forms.Keys.F1);
            this.dtm_Date2.Properties.Mask.EditMask = "0000-00-00";
            this.dtm_Date2.Properties.Mask.MaskType = DevExpress.XtraEditors.Mask.MaskType.Simple;
            this.dtm_Date2.Properties.Mask.UseMaskAsDisplayFormat = true;
            this.dtm_Date2.Properties.VistaDisplayMode = DevExpress.Utils.DefaultBoolean.False;
            this.dtm_Date2.Size = new System.Drawing.Size(95, 22);
            this.dtm_Date2.TabIndex = 2;
            this.dtm_Date2.Leave += new System.EventHandler(this.dtm_Date2_Leave);
            // 
            // labelControl17
            // 
            this.labelControl17.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl17.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl17.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl17.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.labelControl17.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl17.Location = new System.Drawing.Point(41, 80);
            this.labelControl17.Name = "labelControl17";
            this.labelControl17.Size = new System.Drawing.Size(128, 18);
            this.labelControl17.TabIndex = 1249;
            this.labelControl17.Text = " [ Result Data ]";
            // 
            // grd_List
            // 
            this.grd_List.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.grd_List.Font = new System.Drawing.Font("Tahoma", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.grd_List.Location = new System.Drawing.Point(41, 100);
            this.grd_List.LookAndFeel.SkinName = "Blueprint";
            this.grd_List.MainView = this.grd_List_View;
            this.grd_List.Name = "grd_List";
            this.grd_List.RepositoryItems.AddRange(new DevExpress.XtraEditors.Repository.RepositoryItem[] {
            this.repositoryItemPictureEdit5,
            this.repositoryItemMemoEdit5,
            this.repositoryItemCheckEdit5});
            this.grd_List.Size = new System.Drawing.Size(1066, 660);
            this.grd_List.TabIndex = 0;
            this.grd_List.ViewCollection.AddRange(new DevExpress.XtraGrid.Views.Base.BaseView[] {
            this.grd_List_View});
            // 
            // grd_List_View
            // 
            this.grd_List_View.Appearance.FilterPanel.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.FilterPanel.Options.UseFont = true;
            this.grd_List_View.Appearance.FixedLine.BackColor = System.Drawing.Color.Black;
            this.grd_List_View.Appearance.FixedLine.Options.UseBackColor = true;
            this.grd_List_View.Appearance.FocusedCell.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.grd_List_View.Appearance.FocusedCell.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.grd_List_View.Appearance.FocusedCell.Options.UseBackColor = true;
            this.grd_List_View.Appearance.FocusedCell.Options.UseForeColor = true;
            this.grd_List_View.Appearance.FooterPanel.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.FooterPanel.Options.UseFont = true;
            this.grd_List_View.Appearance.GroupFooter.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.GroupFooter.Options.UseFont = true;
            this.grd_List_View.Appearance.GroupPanel.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.GroupPanel.Options.UseFont = true;
            this.grd_List_View.Appearance.GroupRow.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.Appearance.GroupRow.Options.UseFont = true;
            this.grd_List_View.AppearancePrint.EvenRow.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.grd_List_View.AppearancePrint.EvenRow.ForeColor = System.Drawing.Color.Black;
            this.grd_List_View.AppearancePrint.EvenRow.Options.UseFont = true;
            this.grd_List_View.AppearancePrint.EvenRow.Options.UseForeColor = true;
            this.grd_List_View.AppearancePrint.HeaderPanel.BackColor = System.Drawing.Color.White;
            this.grd_List_View.AppearancePrint.HeaderPanel.BorderColor = System.Drawing.Color.Black;
            this.grd_List_View.AppearancePrint.HeaderPanel.Font = new System.Drawing.Font("맑은 고딕", 9F);
            this.grd_List_View.AppearancePrint.HeaderPanel.Options.UseBackColor = true;
            this.grd_List_View.AppearancePrint.HeaderPanel.Options.UseBorderColor = true;
            this.grd_List_View.AppearancePrint.HeaderPanel.Options.UseFont = true;
            this.grd_List_View.AppearancePrint.Row.BorderColor = System.Drawing.Color.Black;
            this.grd_List_View.AppearancePrint.Row.Font = new System.Drawing.Font("맑은 고딕", 9F);
            this.grd_List_View.AppearancePrint.Row.Options.UseBorderColor = true;
            this.grd_List_View.AppearancePrint.Row.Options.UseFont = true;
            this.grd_List_View.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Simple;
            this.grd_List_View.ColumnPanelRowHeight = 35;
            this.grd_List_View.Columns.AddRange(new DevExpress.XtraGrid.Columns.GridColumn[] {
            this.gridColumn5,
            this.gridColumn6,
            this.gridColumn17,
            this.gridColumn18,
            this.gridColumn4,
            this.amount,
            this.gridColumn19,
            this.gridColumn2,
            this.gridColumn3});
            this.grd_List_View.FixedLineWidth = 1;
            this.grd_List_View.GridControl = this.grd_List;
            this.grd_List_View.GroupSummary.AddRange(new DevExpress.XtraGrid.GridSummaryItem[] {
            new DevExpress.XtraGrid.GridGroupSummaryItem(DevExpress.Data.SummaryItemType.Sum, "amount", this.amount, "{0:#,##0}")});
            this.grd_List_View.HorzScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            this.grd_List_View.IndicatorWidth = 30;
            this.grd_List_View.Name = "grd_List_View";
            this.grd_List_View.OptionsBehavior.AutoExpandAllGroups = true;
            this.grd_List_View.OptionsBehavior.Editable = false;
            this.grd_List_View.OptionsNavigation.AutoFocusNewRow = true;
            this.grd_List_View.OptionsPrint.PrintFooter = false;
            this.grd_List_View.OptionsPrint.PrintGroupFooter = false;
            this.grd_List_View.OptionsPrint.PrintHorzLines = false;
            this.grd_List_View.OptionsPrint.PrintVertLines = false;
            this.grd_List_View.OptionsSelection.EnableAppearanceHideSelection = false;
            this.grd_List_View.OptionsView.AllowHtmlDrawHeaders = true;
            this.grd_List_View.OptionsView.ColumnAutoWidth = false;
            this.grd_List_View.OptionsView.EnableAppearanceEvenRow = true;
            this.grd_List_View.OptionsView.RowAutoHeight = true;
            this.grd_List_View.OptionsView.ShowAutoFilterRow = true;
            this.grd_List_View.OptionsView.ShowFooter = true;
            this.grd_List_View.OptionsView.ShowGroupedColumns = true;
            this.grd_List_View.OptionsView.ShowGroupPanel = false;
            this.grd_List_View.OptionsView.ShowHorizontalLines = DevExpress.Utils.DefaultBoolean.True;
            this.grd_List_View.OptionsView.ShowVerticalLines = DevExpress.Utils.DefaultBoolean.True;
            this.grd_List_View.RowHeight = 10;
            this.grd_List_View.VertScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            this.grd_List_View.DoubleClick += new System.EventHandler(this.grd_List_View_DoubleClick);
            // 
            // gridColumn5
            // 
            this.gridColumn5.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn5.AppearanceCell.Options.UseFont = true;
            this.gridColumn5.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn5.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.gridColumn5.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn5.AppearanceHeader.Options.UseFont = true;
            this.gridColumn5.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn5.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn5.Caption = "일시";
            this.gridColumn5.FieldName = "issue_date";
            this.gridColumn5.Name = "gridColumn5";
            this.gridColumn5.OptionsColumn.AllowEdit = false;
            this.gridColumn5.Visible = true;
            this.gridColumn5.VisibleIndex = 0;
            this.gridColumn5.Width = 100;
            // 
            // gridColumn6
            // 
            this.gridColumn6.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn6.AppearanceCell.Options.UseFont = true;
            this.gridColumn6.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn6.AppearanceHeader.Options.UseFont = true;
            this.gridColumn6.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn6.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn6.Caption = "지출품의 번호";
            this.gridColumn6.FieldName = "expense_no";
            this.gridColumn6.Name = "gridColumn6";
            this.gridColumn6.Visible = true;
            this.gridColumn6.VisibleIndex = 1;
            this.gridColumn6.Width = 90;
            // 
            // gridColumn17
            // 
            this.gridColumn17.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn17.AppearanceCell.Options.UseFont = true;
            this.gridColumn17.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn17.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.gridColumn17.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn17.AppearanceHeader.Options.UseFont = true;
            this.gridColumn17.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn17.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn17.AppearanceHeader.TextOptions.Trimming = DevExpress.Utils.Trimming.EllipsisCharacter;
            this.gridColumn17.Caption = "거래선";
            this.gridColumn17.FieldName = "customer";
            this.gridColumn17.Name = "gridColumn17";
            this.gridColumn17.OptionsColumn.AllowEdit = false;
            this.gridColumn17.OptionsColumn.ReadOnly = true;
            this.gridColumn17.Visible = true;
            this.gridColumn17.VisibleIndex = 2;
            this.gridColumn17.Width = 140;
            // 
            // gridColumn18
            // 
            this.gridColumn18.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn18.AppearanceCell.Options.UseFont = true;
            this.gridColumn18.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn18.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.gridColumn18.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn18.AppearanceHeader.Options.UseFont = true;
            this.gridColumn18.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn18.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn18.Caption = "사용 목적";
            this.gridColumn18.FieldName = "subject";
            this.gridColumn18.Name = "gridColumn18";
            this.gridColumn18.OptionsColumn.AllowEdit = false;
            this.gridColumn18.OptionsColumn.ReadOnly = true;
            this.gridColumn18.Visible = true;
            this.gridColumn18.VisibleIndex = 3;
            this.gridColumn18.Width = 140;
            // 
            // gridColumn4
            // 
            this.gridColumn4.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn4.AppearanceCell.Options.UseFont = true;
            this.gridColumn4.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn4.AppearanceHeader.Options.UseFont = true;
            this.gridColumn4.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn4.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn4.Caption = "적요";
            this.gridColumn4.FieldName = "remark";
            this.gridColumn4.Name = "gridColumn4";
            this.gridColumn4.Visible = true;
            this.gridColumn4.VisibleIndex = 4;
            this.gridColumn4.Width = 200;
            // 
            // amount
            // 
            this.amount.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.amount.AppearanceCell.Options.UseFont = true;
            this.amount.AppearanceCell.Options.UseTextOptions = true;
            this.amount.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Far;
            this.amount.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.amount.AppearanceHeader.Options.UseFont = true;
            this.amount.AppearanceHeader.Options.UseTextOptions = true;
            this.amount.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.amount.Caption = "지불 금액 (\\)";
            this.amount.FieldName = "amount";
            this.amount.Name = "amount";
            this.amount.OptionsColumn.AllowEdit = false;
            this.amount.OptionsColumn.ReadOnly = true;
            this.amount.Summary.AddRange(new DevExpress.XtraGrid.GridSummaryItem[] {
            new DevExpress.XtraGrid.GridColumnSummaryItem(DevExpress.Data.SummaryItemType.Sum, "amount", "{0:#,##0}")});
            this.amount.Visible = true;
            this.amount.VisibleIndex = 5;
            this.amount.Width = 90;
            // 
            // gridColumn19
            // 
            this.gridColumn19.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn19.AppearanceCell.Options.UseFont = true;
            this.gridColumn19.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn19.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn19.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn19.AppearanceHeader.Options.UseFont = true;
            this.gridColumn19.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn19.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn19.Caption = "사용 부서";
            this.gridColumn19.FieldName = "dept";
            this.gridColumn19.Name = "gridColumn19";
            this.gridColumn19.OptionsColumn.AllowEdit = false;
            this.gridColumn19.OptionsColumn.ReadOnly = true;
            this.gridColumn19.Visible = true;
            this.gridColumn19.VisibleIndex = 6;
            this.gridColumn19.Width = 90;
            // 
            // gridColumn2
            // 
            this.gridColumn2.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn2.AppearanceCell.Options.UseFont = true;
            this.gridColumn2.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn2.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn2.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn2.AppearanceHeader.Options.UseFont = true;
            this.gridColumn2.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn2.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn2.Caption = "직책";
            this.gridColumn2.FieldName = "position";
            this.gridColumn2.Name = "gridColumn2";
            this.gridColumn2.Visible = true;
            this.gridColumn2.VisibleIndex = 7;
            // 
            // gridColumn3
            // 
            this.gridColumn3.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn3.AppearanceCell.Options.UseFont = true;
            this.gridColumn3.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn3.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn3.AppearanceHeader.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn3.AppearanceHeader.Options.UseFont = true;
            this.gridColumn3.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn3.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn3.Caption = "작성자";
            this.gridColumn3.FieldName = "w_name";
            this.gridColumn3.Name = "gridColumn3";
            this.gridColumn3.Visible = true;
            this.gridColumn3.VisibleIndex = 8;
            // 
            // repositoryItemPictureEdit5
            // 
            this.repositoryItemPictureEdit5.CustomHeight = 10;
            this.repositoryItemPictureEdit5.Name = "repositoryItemPictureEdit5";
            this.repositoryItemPictureEdit5.NullText = " ";
            // 
            // repositoryItemMemoEdit5
            // 
            this.repositoryItemMemoEdit5.Name = "repositoryItemMemoEdit5";
            this.repositoryItemMemoEdit5.ReadOnly = true;
            this.repositoryItemMemoEdit5.ScrollBars = System.Windows.Forms.ScrollBars.None;
            // 
            // repositoryItemCheckEdit5
            // 
            this.repositoryItemCheckEdit5.AutoHeight = false;
            this.repositoryItemCheckEdit5.Caption = "";
            this.repositoryItemCheckEdit5.Name = "repositoryItemCheckEdit5";
            this.repositoryItemCheckEdit5.ValueChecked = "True";
            this.repositoryItemCheckEdit5.ValueGrayed = "";
            this.repositoryItemCheckEdit5.ValueUnchecked = "False";
            // 
            // labelControl16
            // 
            this.labelControl16.Appearance.BackColor = System.Drawing.Color.Black;
            this.labelControl16.Appearance.Font = new System.Drawing.Font("Tahoma", 1F);
            this.labelControl16.Appearance.ForeColor = System.Drawing.Color.White;
            this.labelControl16.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.labelControl16.Location = new System.Drawing.Point(169, 94);
            this.labelControl16.LookAndFeel.Style = DevExpress.LookAndFeel.LookAndFeelStyle.Office2003;
            this.labelControl16.LookAndFeel.UseDefaultLookAndFeel = false;
            this.labelControl16.Name = "labelControl16";
            this.labelControl16.Size = new System.Drawing.Size(42, 4);
            this.labelControl16.TabIndex = 1248;
            // 
            // pop_FM_ID
            // 
            this.pop_FM_ID.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pop_FM_ID.EditValue = "";
            this.pop_FM_ID.EnterMoveNextControl = true;
            this.pop_FM_ID.Location = new System.Drawing.Point(384, 42);
            this.pop_FM_ID.Name = "pop_FM_ID";
            this.pop_FM_ID.Properties.AllowNullInput = DevExpress.Utils.DefaultBoolean.True;
            this.pop_FM_ID.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.pop_FM_ID.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.pop_FM_ID.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.pop_FM_ID.Properties.Appearance.Options.UseBackColor = true;
            this.pop_FM_ID.Properties.Appearance.Options.UseFont = true;
            this.pop_FM_ID.Properties.Appearance.Options.UseForeColor = true;
            this.pop_FM_ID.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.pop_FM_ID.Properties.AppearanceFocused.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.pop_FM_ID.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.pop_FM_ID.Properties.AppearanceFocused.Options.UseForeColor = true;
            this.pop_FM_ID.Properties.Buttons.AddRange(new DevExpress.XtraEditors.Controls.EditorButton[] {
            new DevExpress.XtraEditors.Controls.EditorButton(DevExpress.XtraEditors.Controls.ButtonPredefines.Combo)});
            this.pop_FM_ID.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.pop_FM_ID.Properties.CloseUpKey = new DevExpress.Utils.KeyShortcut(System.Windows.Forms.Keys.F1);
            this.pop_FM_ID.Properties.MaxLength = 6;
            this.pop_FM_ID.Properties.PopupSizeable = false;
            this.pop_FM_ID.Properties.ShowPopupCloseButton = false;
            this.pop_FM_ID.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.Standard;
            this.pop_FM_ID.Size = new System.Drawing.Size(60, 22);
            this.pop_FM_ID.TabIndex = 3;
            this.pop_FM_ID.Popup += new System.EventHandler(this.pop_FM_ID_Popup);
            this.pop_FM_ID.Enter += new System.EventHandler(this.pop_FM_ID_Enter);
            this.pop_FM_ID.Leave += new System.EventHandler(this.pop_FM_ID_Leave);
            // 
            // labelControl28
            // 
            this.labelControl28.Appearance.BackColor = System.Drawing.Color.White;
            this.labelControl28.Appearance.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl28.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.labelControl28.Location = new System.Drawing.Point(337, 45);
            this.labelControl28.Name = "labelControl28";
            this.labelControl28.Size = new System.Drawing.Size(43, 15);
            this.labelControl28.TabIndex = 1282;
            this.labelControl28.Text = "작성자 :";
            // 
            // txt_FM_Name
            // 
            this.txt_FM_Name.Cursor = System.Windows.Forms.Cursors.Hand;
            this.txt_FM_Name.EditValue = "";
            this.txt_FM_Name.Location = new System.Drawing.Point(445, 42);
            this.txt_FM_Name.Name = "txt_FM_Name";
            this.txt_FM_Name.Properties.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.txt_FM_Name.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txt_FM_Name.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_FM_Name.Properties.Appearance.Options.UseBackColor = true;
            this.txt_FM_Name.Properties.Appearance.Options.UseFont = true;
            this.txt_FM_Name.Properties.Appearance.Options.UseForeColor = true;
            this.txt_FM_Name.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.txt_FM_Name.Properties.AppearanceFocused.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_FM_Name.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_FM_Name.Properties.AppearanceFocused.Options.UseForeColor = true;
            this.txt_FM_Name.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.txt_FM_Name.Properties.ReadOnly = true;
            this.txt_FM_Name.Size = new System.Drawing.Size(73, 22);
            this.txt_FM_Name.TabIndex = 1281;
            // 
            // pop_Help1
            // 
            this.pop_Help1.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
            this.pop_Help1.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Default;
            this.pop_Help1.Controls.Add(this.lbl_Title);
            this.pop_Help1.Controls.Add(this.labelControl57);
            this.pop_Help1.Controls.Add(this.grd_Help1);
            this.pop_Help1.Controls.Add(this.cmd_Close1);
            this.pop_Help1.Controls.Add(this.txt_DESC);
            this.pop_Help1.Location = new System.Drawing.Point(1121, 100);
            this.pop_Help1.Name = "pop_Help1";
            this.pop_Help1.Size = new System.Drawing.Size(397, 374);
            this.pop_Help1.TabIndex = 1283;
            // 
            // lbl_Title
            // 
            this.lbl_Title.Appearance.BackColor = System.Drawing.Color.Gray;
            this.lbl_Title.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbl_Title.Appearance.ForeColor = System.Drawing.Color.White;
            this.lbl_Title.Appearance.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.lbl_Title.AutoSizeMode = DevExpress.XtraEditors.LabelAutoSizeMode.None;
            this.lbl_Title.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Style3D;
            this.lbl_Title.Location = new System.Drawing.Point(9, 10);
            this.lbl_Title.Name = "lbl_Title";
            this.lbl_Title.Size = new System.Drawing.Size(379, 27);
            this.lbl_Title.TabIndex = 33;
            this.lbl_Title.Text = "[ CODE ]";
            // 
            // labelControl57
            // 
            this.labelControl57.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelControl57.Location = new System.Drawing.Point(12, 46);
            this.labelControl57.Name = "labelControl57";
            this.labelControl57.Size = new System.Drawing.Size(91, 15);
            this.labelControl57.TabIndex = 32;
            this.labelControl57.Text = "Code Description";
            // 
            // grd_Help1
            // 
            this.grd_Help1.Font = new System.Drawing.Font("Tahoma", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            gridLevelNode1.RelationName = "Level1";
            this.grd_Help1.LevelTree.Nodes.AddRange(new DevExpress.XtraGrid.GridLevelNode[] {
            gridLevelNode1});
            this.grd_Help1.Location = new System.Drawing.Point(9, 69);
            this.grd_Help1.LookAndFeel.SkinName = "DevExpress Dark Style";
            this.grd_Help1.MainView = this.grd_Help1_View;
            this.grd_Help1.Name = "grd_Help1";
            this.grd_Help1.Size = new System.Drawing.Size(379, 272);
            this.grd_Help1.TabIndex = 22;
            this.grd_Help1.ViewCollection.AddRange(new DevExpress.XtraGrid.Views.Base.BaseView[] {
            this.grd_Help1_View});
            this.grd_Help1.DoubleClick += new System.EventHandler(this.grd_Help1_DoubleClick);
            this.grd_Help1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.grd_Help1_KeyDown);
            // 
            // grd_Help1_View
            // 
            this.grd_Help1_View.Appearance.FocusedCell.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.grd_Help1_View.Appearance.FocusedCell.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.grd_Help1_View.Appearance.FocusedCell.Options.UseBackColor = true;
            this.grd_Help1_View.Appearance.FocusedCell.Options.UseForeColor = true;
            this.grd_Help1_View.Appearance.FocusedRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.grd_Help1_View.Appearance.FocusedRow.ForeColor = System.Drawing.Color.White;
            this.grd_Help1_View.Appearance.FocusedRow.Options.UseBackColor = true;
            this.grd_Help1_View.Appearance.FocusedRow.Options.UseForeColor = true;
            this.grd_Help1_View.BorderStyle = DevExpress.XtraEditors.Controls.BorderStyles.Simple;
            this.grd_Help1_View.ColumnPanelRowHeight = 30;
            this.grd_Help1_View.Columns.AddRange(new DevExpress.XtraGrid.Columns.GridColumn[] {
            this.col_CODE1,
            this.gridColumn49});
            this.grd_Help1_View.GridControl = this.grd_Help1;
            this.grd_Help1_View.HorzScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Never;
            this.grd_Help1_View.IndicatorWidth = 40;
            this.grd_Help1_View.Name = "grd_Help1_View";
            this.grd_Help1_View.OptionsBehavior.Editable = false;
            this.grd_Help1_View.OptionsNavigation.AutoFocusNewRow = true;
            this.grd_Help1_View.OptionsSelection.MultiSelectMode = DevExpress.XtraGrid.Views.Grid.GridMultiSelectMode.CellSelect;
            this.grd_Help1_View.OptionsView.AllowHtmlDrawHeaders = true;
            this.grd_Help1_View.OptionsView.EnableAppearanceEvenRow = true;
            this.grd_Help1_View.OptionsView.RowAutoHeight = true;
            this.grd_Help1_View.OptionsView.ShowGroupPanel = false;
            this.grd_Help1_View.PreviewLineCount = 100;
            this.grd_Help1_View.VertScrollVisibility = DevExpress.XtraGrid.Views.Base.ScrollVisibility.Always;
            // 
            // col_CODE1
            // 
            this.col_CODE1.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.col_CODE1.AppearanceCell.Options.UseFont = true;
            this.col_CODE1.AppearanceCell.Options.UseTextOptions = true;
            this.col_CODE1.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.col_CODE1.AppearanceCell.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Center;
            this.col_CODE1.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.col_CODE1.AppearanceHeader.Options.UseFont = true;
            this.col_CODE1.AppearanceHeader.Options.UseTextOptions = true;
            this.col_CODE1.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.col_CODE1.AppearanceHeader.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Center;
            this.col_CODE1.Caption = "Code";
            this.col_CODE1.FieldName = "CODE";
            this.col_CODE1.Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            this.col_CODE1.Name = "col_CODE1";
            this.col_CODE1.Visible = true;
            this.col_CODE1.VisibleIndex = 0;
            this.col_CODE1.Width = 60;
            // 
            // gridColumn49
            // 
            this.gridColumn49.AppearanceCell.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.gridColumn49.AppearanceCell.Options.UseFont = true;
            this.gridColumn49.AppearanceCell.Options.UseTextOptions = true;
            this.gridColumn49.AppearanceCell.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Near;
            this.gridColumn49.AppearanceCell.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Center;
            this.gridColumn49.AppearanceHeader.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold);
            this.gridColumn49.AppearanceHeader.Options.UseFont = true;
            this.gridColumn49.AppearanceHeader.Options.UseTextOptions = true;
            this.gridColumn49.AppearanceHeader.TextOptions.HAlignment = DevExpress.Utils.HorzAlignment.Center;
            this.gridColumn49.AppearanceHeader.TextOptions.VAlignment = DevExpress.Utils.VertAlignment.Center;
            this.gridColumn49.Caption = "Code Description";
            this.gridColumn49.FieldName = "DESC";
            this.gridColumn49.Fixed = DevExpress.XtraGrid.Columns.FixedStyle.Left;
            this.gridColumn49.Name = "gridColumn49";
            this.gridColumn49.Visible = true;
            this.gridColumn49.VisibleIndex = 1;
            this.gridColumn49.Width = 261;
            // 
            // cmd_Close1
            // 
            this.cmd_Close1.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmd_Close1.Appearance.Options.UseFont = true;
            this.cmd_Close1.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Close1.Image")));
            this.cmd_Close1.Location = new System.Drawing.Point(284, 342);
            this.cmd_Close1.Name = "cmd_Close1";
            this.cmd_Close1.Size = new System.Drawing.Size(104, 23);
            this.cmd_Close1.TabIndex = 27;
            this.cmd_Close1.Text = "[ Quit ]";
            this.cmd_Close1.Click += new System.EventHandler(this.cmd_Close1_Click);
            // 
            // txt_DESC
            // 
            this.txt_DESC.EditValue = "";
            this.txt_DESC.EnterMoveNextControl = true;
            this.txt_DESC.Location = new System.Drawing.Point(107, 43);
            this.txt_DESC.Name = "txt_DESC";
            this.txt_DESC.Properties.Appearance.BackColor = System.Drawing.Color.White;
            this.txt_DESC.Properties.Appearance.Font = new System.Drawing.Font("Segoe UI Semibold", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txt_DESC.Properties.Appearance.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(32)))), ((int)(((byte)(32)))), ((int)(((byte)(32)))));
            this.txt_DESC.Properties.Appearance.Options.UseBackColor = true;
            this.txt_DESC.Properties.Appearance.Options.UseFont = true;
            this.txt_DESC.Properties.Appearance.Options.UseForeColor = true;
            this.txt_DESC.Properties.AppearanceFocused.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(128)))));
            this.txt_DESC.Properties.AppearanceFocused.Options.UseBackColor = true;
            this.txt_DESC.Properties.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
            this.txt_DESC.Size = new System.Drawing.Size(263, 22);
            this.txt_DESC.TabIndex = 21;
            this.txt_DESC.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txt_DESC_KeyDown);
            // 
            // cmd_Make_Expense
            // 
            this.cmd_Make_Expense.Appearance.BackColor = System.Drawing.Color.Transparent;
            this.cmd_Make_Expense.Appearance.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.cmd_Make_Expense.Appearance.Options.UseBackColor = true;
            this.cmd_Make_Expense.Appearance.Options.UseFont = true;
            this.cmd_Make_Expense.Cursor = System.Windows.Forms.Cursors.Hand;
            this.cmd_Make_Expense.Image = ((System.Drawing.Image)(resources.GetObject("cmd_Make_Expense.Image")));
            this.cmd_Make_Expense.ImageLocation = DevExpress.XtraEditors.ImageLocation.TopCenter;
            this.cmd_Make_Expense.Location = new System.Drawing.Point(948, 11);
            this.cmd_Make_Expense.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.cmd_Make_Expense.Name = "cmd_Make_Expense";
            this.cmd_Make_Expense.Size = new System.Drawing.Size(88, 44);
            this.cmd_Make_Expense.TabIndex = 5;
            this.cmd_Make_Expense.Text = "지출품의 작성";
            this.cmd_Make_Expense.Click += new System.EventHandler(this.cmd_Make_Expense_Click);
            // 
            // labelControl4
            // 
            this.labelControl4.Appearance.BackColor = System.Drawing.Color.White;
            this.labelControl4.Appearance.Font = new System.Drawing.Font("맑은 고딕", 9F, System.Drawing.FontStyle.Bold);
            this.labelControl4.Appearance.ForeColor = System.Drawing.Color.Silver;
            this.labelControl4.Location = new System.Drawing.Point(217, 80);
            this.labelControl4.Name = "labelControl4";
            this.labelControl4.Size = new System.Drawing.Size(253, 15);
            this.labelControl4.TabIndex = 1284;
            this.labelControl4.Text = "* Grid 더블 클릭시 관리 화면으로 이동 합니다.";
            // 
            // frmOM_Expense_Search
            // 
            this.Appearance.BackColor = System.Drawing.Color.White;
            this.Appearance.Options.UseBackColor = true;
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoScroll = true;
            this.ClientSize = new System.Drawing.Size(1299, 630);
            this.Controls.Add(this.labelControl4);
            this.Controls.Add(this.cmd_Make_Expense);
            this.Controls.Add(this.pop_Help1);
            this.Controls.Add(this.pop_FM_ID);
            this.Controls.Add(this.labelControl28);
            this.Controls.Add(this.txt_FM_Name);
            this.Controls.Add(this.labelControl17);
            this.Controls.Add(this.grd_List);
            this.Controls.Add(this.labelControl16);
            this.Controls.Add(this.dtm_Date2);
            this.Controls.Add(this.labelControl2);
            this.Controls.Add(this.labelControl3);
            this.Controls.Add(this.dtm_Date1);
            this.Controls.Add(this.cmd_Search);
            this.Controls.Add(this.cmd_Quit);
            this.Controls.Add(this.pictureEdit1);
            this.Controls.Add(this.labelControl1);
            this.Name = "frmOM_Expense_Search";
            this.Text = "[ 지출품의 조회 ]";
            this.Shown += new System.EventHandler(this.frmOM_Expense_Search_Shown);
            ((System.ComponentModel.ISupportInitialize)(this.pictureEdit1.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date1.Properties.CalendarTimeProperties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date1.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date2.Properties.CalendarTimeProperties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dtm_Date2.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_List_View)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemPictureEdit5)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemMemoEdit5)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.repositoryItemCheckEdit5)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pop_FM_ID.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_FM_Name.Properties)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pop_Help1)).EndInit();
            this.pop_Help1.ResumeLayout(false);
            this.pop_Help1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.grd_Help1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.grd_Help1_View)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.txt_DESC.Properties)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private DevExpress.XtraEditors.SimpleButton cmd_Search;
        private DevExpress.XtraEditors.SimpleButton cmd_Quit;
        private DevExpress.XtraEditors.PictureEdit pictureEdit1;
        private DevExpress.XtraEditors.LabelControl labelControl1;
        private DevExpress.XtraEditors.LabelControl labelControl3;
        public DevExpress.XtraEditors.DateEdit dtm_Date1;
        private DevExpress.XtraEditors.LabelControl labelControl2;
        public DevExpress.XtraEditors.DateEdit dtm_Date2;
        private DevExpress.XtraEditors.LabelControl labelControl17;
        private DevExpress.XtraGrid.GridControl grd_List;
        private DevExpress.XtraGrid.Views.Grid.GridView grd_List_View;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn5;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn17;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn18;
        private DevExpress.XtraGrid.Columns.GridColumn amount;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn19;
        private DevExpress.XtraEditors.Repository.RepositoryItemPictureEdit repositoryItemPictureEdit5;
        private DevExpress.XtraEditors.Repository.RepositoryItemMemoEdit repositoryItemMemoEdit5;
        private DevExpress.XtraEditors.Repository.RepositoryItemCheckEdit repositoryItemCheckEdit5;
        private DevExpress.XtraEditors.LabelControl labelControl16;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn2;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn3;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn4;
        public DevExpress.XtraEditors.PopupContainerEdit pop_FM_ID;
        private DevExpress.XtraEditors.LabelControl labelControl28;
        public DevExpress.XtraEditors.TextEdit txt_FM_Name;
        private DevExpress.XtraEditors.PopupContainerControl pop_Help1;
        private DevExpress.XtraEditors.LabelControl lbl_Title;
        private DevExpress.XtraEditors.LabelControl labelControl57;
        private DevExpress.XtraGrid.GridControl grd_Help1;
        private DevExpress.XtraGrid.Views.Grid.GridView grd_Help1_View;
        public DevExpress.XtraGrid.Columns.GridColumn col_CODE1;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn49;
        private DevExpress.XtraEditors.SimpleButton cmd_Close1;
        public DevExpress.XtraEditors.TextEdit txt_DESC;
        private DevExpress.XtraGrid.Columns.GridColumn gridColumn6;
        private DevExpress.XtraEditors.SimpleButton cmd_Make_Expense;
        private DevExpress.XtraEditors.LabelControl labelControl4;
    }
}