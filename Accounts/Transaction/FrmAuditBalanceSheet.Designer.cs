namespace SWOT_MFG
{
    partial class FrmAuditBalanceSheet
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAuditBalanceSheet));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.pnlProfit = new System.Windows.Forms.Panel();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GrdPrdSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblsch1 = new System.Windows.Forms.Label();
            this.lblhead1 = new System.Windows.Forms.Label();
            this.btnPnlCancel = new System.Windows.Forms.Button();
            this.btnOk = new System.Windows.Forms.Button();
            this.Lblmandatory = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdTrial = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnSExport = new System.Windows.Forms.Button();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.txtAccYearN = new System.Windows.Forms.TextBox();
            this.LblToDate = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.LblS4 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblS3 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.TxtAccountingYear = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblEntryDate = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.btnSchReport = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.pnlbalansheet = new System.Windows.Forms.Panel();
            this.GrdBalSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblSchedule = new System.Windows.Forms.Label();
            this.lblHead = new System.Windows.Forms.Label();
            this.btnbCancel = new System.Windows.Forms.Button();
            this.btnbOk = new System.Windows.Forms.Button();
            this.GridBalance = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.btnBalSchReport = new System.Windows.Forms.Button();
            this.btnBalCancel = new System.Windows.Forms.Button();
            this.btnBalview = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewLinkColumn();
            this.dataGridViewLinkColumn4 = new System.Windows.Forms.DataGridViewLinkColumn();
            this.PrintPl = new System.Windows.Forms.Button();
            this.PrintBalSheet = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewLinkColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn11 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tabControl1.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.pnlProfit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPrdSch)).BeginInit();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.tabPage2.SuspendLayout();
            this.pnlbalansheet.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBalSch)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridBalance)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(1264, 597);
            this.tabControl1.TabIndex = 0;
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.tabPage1.Controls.Add(this.pnlProfit);
            this.tabPage1.Controls.Add(this.Lblmandatory);
            this.tabPage1.Controls.Add(this.groupBox2);
            this.tabPage1.Controls.Add(this.groupBox1);
            this.tabPage1.Controls.Add(this.btnSchReport);
            this.tabPage1.Controls.Add(this.BtnCancel);
            this.tabPage1.Controls.Add(this.BtnSubmit);
            this.tabPage1.Location = new System.Drawing.Point(4, 27);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(1256, 566);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Profit & Loss";
            // 
            // pnlProfit
            // 
            this.pnlProfit.Controls.Add(this.BtnExport);
            this.pnlProfit.Controls.Add(this.GrdPrdSch);
            this.pnlProfit.Controls.Add(this.lblsch1);
            this.pnlProfit.Controls.Add(this.lblhead1);
            this.pnlProfit.Controls.Add(this.btnPnlCancel);
            this.pnlProfit.Controls.Add(this.btnOk);
            this.pnlProfit.Location = new System.Drawing.Point(3, 46);
            this.pnlProfit.Name = "pnlProfit";
            this.pnlProfit.Size = new System.Drawing.Size(1250, 469);
            this.pnlProfit.TabIndex = 114;
            this.pnlProfit.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(865, 12);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(164, 25);
            this.BtnExport.TabIndex = 435;
            this.BtnExport.Text = "&Export to Excel";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GrdPrdSch
            // 
            this.GrdPrdSch.AllowEditing = false;
            this.GrdPrdSch.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdPrdSch.AutoGenerateColumns = false;
            this.GrdPrdSch.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdPrdSch.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPrdSch.ColumnInfo = "7,0,0,0,0,105,Columns:5{Width:98;}\t6{Visible:False;}\t";
            this.GrdPrdSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.GrdPrdSch.Location = new System.Drawing.Point(4, 45);
            this.GrdPrdSch.Name = "GrdPrdSch";
            this.GrdPrdSch.NewRowWatermark = "Click to add new row";
            this.GrdPrdSch.Rows.Count = 4;
            this.GrdPrdSch.Rows.DefaultSize = 21;
            this.GrdPrdSch.Rows.Fixed = 4;
            this.GrdPrdSch.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdPrdSch.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdPrdSch.ShowCellLabels = true;
            this.GrdPrdSch.ShowCursor = true;
            this.GrdPrdSch.Size = new System.Drawing.Size(1246, 353);
            this.GrdPrdSch.StyleInfo = resources.GetString("GrdPrdSch.StyleInfo");
            this.GrdPrdSch.TabIndex = 434;
            this.GrdPrdSch.Tree.LineColor = System.Drawing.Color.Black;
            this.GrdPrdSch.Click += new System.EventHandler(this.GrdPrdSch_Click);
            this.GrdPrdSch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPrdSch_KeyDown);
            // 
            // lblsch1
            // 
            this.lblsch1.AutoSize = true;
            this.lblsch1.ForeColor = System.Drawing.Color.Blue;
            this.lblsch1.Location = new System.Drawing.Point(611, 20);
            this.lblsch1.Name = "lblsch1";
            this.lblsch1.Size = new System.Drawing.Size(46, 18);
            this.lblsch1.TabIndex = 122;
            this.lblsch1.Text = "label1";
            // 
            // lblhead1
            // 
            this.lblhead1.AutoSize = true;
            this.lblhead1.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(64)))), ((int)(((byte)(0)))));
            this.lblhead1.Location = new System.Drawing.Point(89, 20);
            this.lblhead1.Name = "lblhead1";
            this.lblhead1.Size = new System.Drawing.Size(81, 18);
            this.lblhead1.TabIndex = 121;
            this.lblhead1.Text = "lblSchedule";
            // 
            // btnPnlCancel
            // 
            this.btnPnlCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnPnlCancel.BackgroundImage")));
            this.btnPnlCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnPnlCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnPnlCancel.ForeColor = System.Drawing.Color.White;
            this.btnPnlCancel.Location = new System.Drawing.Point(614, 410);
            this.btnPnlCancel.Margin = new System.Windows.Forms.Padding(4);
            this.btnPnlCancel.Name = "btnPnlCancel";
            this.btnPnlCancel.Size = new System.Drawing.Size(100, 34);
            this.btnPnlCancel.TabIndex = 118;
            this.btnPnlCancel.Text = "C&ancel";
            this.btnPnlCancel.UseVisualStyleBackColor = true;
            this.btnPnlCancel.Click += new System.EventHandler(this.btnPnlCancel_Click);
            // 
            // btnOk
            // 
            this.btnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnOk.BackgroundImage")));
            this.btnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnOk.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnOk.ForeColor = System.Drawing.Color.White;
            this.btnOk.Location = new System.Drawing.Point(506, 410);
            this.btnOk.Margin = new System.Windows.Forms.Padding(4);
            this.btnOk.Name = "btnOk";
            this.btnOk.Size = new System.Drawing.Size(100, 34);
            this.btnOk.TabIndex = 117;
            this.btnOk.Text = "&Print";
            this.btnOk.UseVisualStyleBackColor = true;
            this.btnOk.Visible = false;
            this.btnOk.Click += new System.EventHandler(this.btnOk_Click);
            // 
            // Lblmandatory
            // 
            this.Lblmandatory.AutoSize = true;
            this.Lblmandatory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblmandatory.ForeColor = System.Drawing.Color.Blue;
            this.Lblmandatory.Location = new System.Drawing.Point(691, 526);
            this.Lblmandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.Lblmandatory.Name = "Lblmandatory";
            this.Lblmandatory.Size = new System.Drawing.Size(126, 18);
            this.Lblmandatory.TabIndex = 110;
            this.Lblmandatory.Text = "* Mandatory Fields";
            this.Lblmandatory.Visible = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdTrial);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(3, 85);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1250, 478);
            this.groupBox2.TabIndex = 435;
            this.groupBox2.TabStop = false;
            // 
            // GrdTrial
            // 
            this.GrdTrial.AllowEditing = false;
            this.GrdTrial.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdTrial.AutoGenerateColumns = false;
            this.GrdTrial.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdTrial.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdTrial.ColumnInfo = "7,0,0,0,0,105,Columns:5{Width:98;}\t6{Visible:False;}\t";
            this.GrdTrial.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdTrial.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.GrdTrial.Location = new System.Drawing.Point(3, 22);
            this.GrdTrial.Name = "GrdTrial";
            this.GrdTrial.NewRowWatermark = "Click to add new row";
            this.GrdTrial.Rows.Count = 4;
            this.GrdTrial.Rows.DefaultSize = 21;
            this.GrdTrial.Rows.Fixed = 4;
            this.GrdTrial.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdTrial.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdTrial.ShowCellLabels = true;
            this.GrdTrial.ShowCursor = true;
            this.GrdTrial.Size = new System.Drawing.Size(1244, 453);
            this.GrdTrial.StyleInfo = resources.GetString("GrdTrial.StyleInfo");
            this.GrdTrial.TabIndex = 433;
            this.GrdTrial.Tree.LineColor = System.Drawing.Color.Black;
            this.GrdTrial.Click += new System.EventHandler(this.GrdTrial_Click);
            this.GrdTrial.DoubleClick += new System.EventHandler(this.GrdTrial_DoubleClick);
            this.GrdTrial.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTrial_KeyDown);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.PrintBalSheet);
            this.groupBox1.Controls.Add(this.PrintPl);
            this.groupBox1.Controls.Add(this.BtnSExport);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.txtAccYearN);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.progressBar1);
            this.groupBox1.Controls.Add(this.LblS4);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblS3);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.TxtAccountingYear);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtEntryDate);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.LblS2);
            this.groupBox1.Controls.Add(this.LblEntryDate);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1250, 82);
            this.groupBox1.TabIndex = 434;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // BtnSExport
            // 
            this.BtnSExport.BackgroundImage = global::ISMART.Properties.Resources.ButtonBackgroundImage;
            this.BtnSExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSExport.ForeColor = System.Drawing.Color.White;
            this.BtnSExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnSExport.Image")));
            this.BtnSExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSExport.Location = new System.Drawing.Point(698, 43);
            this.BtnSExport.Name = "BtnSExport";
            this.BtnSExport.Size = new System.Drawing.Size(79, 34);
            this.BtnSExport.TabIndex = 6796;
            this.BtnSExport.Text = "Export";
            this.BtnSExport.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnSExport.UseVisualStyleBackColor = true;
            this.BtnSExport.Visible = false;
            this.BtnSExport.Click += new System.EventHandler(this.BtnSExport_Click);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(20, 17);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(68, 18);
            this.LblEntryNo.TabIndex = 95;
            this.LblEntryNo.Text = "Entry No :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(9, 49);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(79, 18);
            this.LblFromDate.TabIndex = 82;
            this.LblFromDate.Text = "From Date :";
            // 
            // txtAccYearN
            // 
            this.txtAccYearN.BackColor = System.Drawing.Color.White;
            this.txtAccYearN.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccYearN.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccYearN.Location = new System.Drawing.Point(656, 12);
            this.txtAccYearN.Margin = new System.Windows.Forms.Padding(4);
            this.txtAccYearN.Name = "txtAccYearN";
            this.txtAccYearN.ReadOnly = true;
            this.txtAccYearN.Size = new System.Drawing.Size(100, 26);
            this.txtAccYearN.TabIndex = 118;
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.Location = new System.Drawing.Point(379, 52);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(61, 18);
            this.LblToDate.TabIndex = 83;
            this.LblToDate.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(554, 15);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(94, 18);
            this.label1.TabIndex = 119;
            this.label1.Text = "Account Year :";
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(696, 47);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(206, 26);
            this.progressBar1.TabIndex = 117;
            this.progressBar1.Visible = false;
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(550, 54);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 112;
            this.LblS4.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(170, 45);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 85;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(196, 51);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 111;
            this.LblS3.Text = "*";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(522, 48);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 26);
            this.DTP2.TabIndex = 87;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // TxtAccountingYear
            // 
            this.TxtAccountingYear.BackColor = System.Drawing.Color.White;
            this.TxtAccountingYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountingYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountingYear.Location = new System.Drawing.Point(144, 14);
            this.TxtAccountingYear.Margin = new System.Windows.Forms.Padding(4);
            this.TxtAccountingYear.Name = "TxtAccountingYear";
            this.TxtAccountingYear.ReadOnly = true;
            this.TxtAccountingYear.Size = new System.Drawing.Size(73, 26);
            this.TxtAccountingYear.TabIndex = 97;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(219, 49);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 88;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.Color.White;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(443, 13);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.Size = new System.Drawing.Size(100, 26);
            this.TxtEntryDate.TabIndex = 94;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(224, 17);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 90;
            this.LblS1.Text = "*";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.Color.White;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(91, 14);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(53, 26);
            this.TxtEntryNo.TabIndex = 93;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(550, 18);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 91;
            this.LblS2.Text = "*";
            // 
            // LblEntryDate
            // 
            this.LblEntryDate.AutoSize = true;
            this.LblEntryDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryDate.Location = new System.Drawing.Point(361, 16);
            this.LblEntryDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryDate.Name = "LblEntryDate";
            this.LblEntryDate.Size = new System.Drawing.Size(79, 18);
            this.LblEntryDate.TabIndex = 96;
            this.LblEntryDate.Text = "Entry Date :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(590, 43);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 92;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(91, 45);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(100, 26);
            this.TxtFromDate.TabIndex = 84;
            this.TxtFromDate.Tag = "D From Date";
            this.TxtFromDate.Enter += new System.EventHandler(this.TxtFromDate_Enter);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Leave += new System.EventHandler(this.TxtFromDate_Leave);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(443, 48);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(100, 26);
            this.TxtToDate.TabIndex = 86;
            this.TxtToDate.Tag = "D To date";
            this.TxtToDate.Enter += new System.EventHandler(this.TxtToDate_Enter);
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Leave += new System.EventHandler(this.TxtToDate_Leave);
            // 
            // btnSchReport
            // 
            this.btnSchReport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnSchReport.BackgroundImage")));
            this.btnSchReport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnSchReport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnSchReport.ForeColor = System.Drawing.Color.White;
            this.btnSchReport.Location = new System.Drawing.Point(530, 529);
            this.btnSchReport.Margin = new System.Windows.Forms.Padding(4);
            this.btnSchReport.Name = "btnSchReport";
            this.btnSchReport.Size = new System.Drawing.Size(100, 34);
            this.btnSchReport.TabIndex = 116;
            this.btnSchReport.Text = "&Sch. Report";
            this.btnSchReport.UseVisualStyleBackColor = true;
            this.btnSchReport.Visible = false;
            this.btnSchReport.Click += new System.EventHandler(this.btnSchReport_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(422, 529);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 99;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Visible = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(322, 529);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 98;
            this.BtnSubmit.Text = "&View";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Visible = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.tabPage2.Controls.Add(this.pnlbalansheet);
            this.tabPage2.Controls.Add(this.GridBalance);
            this.tabPage2.Controls.Add(this.btnBalSchReport);
            this.tabPage2.Controls.Add(this.btnBalCancel);
            this.tabPage2.Controls.Add(this.btnBalview);
            this.tabPage2.Location = new System.Drawing.Point(4, 27);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(1256, 566);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Balance Sheet";
            // 
            // pnlbalansheet
            // 
            this.pnlbalansheet.Controls.Add(this.GrdBalSch);
            this.pnlbalansheet.Controls.Add(this.lblSchedule);
            this.pnlbalansheet.Controls.Add(this.lblHead);
            this.pnlbalansheet.Controls.Add(this.btnbCancel);
            this.pnlbalansheet.Controls.Add(this.btnbOk);
            this.pnlbalansheet.Location = new System.Drawing.Point(0, 53);
            this.pnlbalansheet.Name = "pnlbalansheet";
            this.pnlbalansheet.Size = new System.Drawing.Size(1250, 465);
            this.pnlbalansheet.TabIndex = 115;
            this.pnlbalansheet.Visible = false;
            // 
            // GrdBalSch
            // 
            this.GrdBalSch.AllowEditing = false;
            this.GrdBalSch.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdBalSch.AutoGenerateColumns = false;
            this.GrdBalSch.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdBalSch.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdBalSch.ColumnInfo = "7,0,0,0,0,105,Columns:5{Width:98;}\t6{Visible:False;}\t";
            this.GrdBalSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.GrdBalSch.Location = new System.Drawing.Point(2, 24);
            this.GrdBalSch.Name = "GrdBalSch";
            this.GrdBalSch.NewRowWatermark = "Click to add new row";
            this.GrdBalSch.Rows.Count = 4;
            this.GrdBalSch.Rows.DefaultSize = 21;
            this.GrdBalSch.Rows.Fixed = 4;
            this.GrdBalSch.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdBalSch.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdBalSch.ShowCellLabels = true;
            this.GrdBalSch.ShowCursor = true;
            this.GrdBalSch.Size = new System.Drawing.Size(1246, 394);
            this.GrdBalSch.StyleInfo = resources.GetString("GrdBalSch.StyleInfo");
            this.GrdBalSch.TabIndex = 435;
            this.GrdBalSch.Tree.LineColor = System.Drawing.Color.Black;
            this.GrdBalSch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdBalSch_KeyDown);
            // 
            // lblSchedule
            // 
            this.lblSchedule.AutoSize = true;
            this.lblSchedule.ForeColor = System.Drawing.Color.Blue;
            this.lblSchedule.Location = new System.Drawing.Point(620, 8);
            this.lblSchedule.Name = "lblSchedule";
            this.lblSchedule.Size = new System.Drawing.Size(81, 18);
            this.lblSchedule.TabIndex = 120;
            this.lblSchedule.Text = "lblSchedule";
            // 
            // lblHead
            // 
            this.lblHead.AutoSize = true;
            this.lblHead.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(64)))), ((int)(((byte)(0)))));
            this.lblHead.Location = new System.Drawing.Point(98, 8);
            this.lblHead.Name = "lblHead";
            this.lblHead.Size = new System.Drawing.Size(81, 18);
            this.lblHead.TabIndex = 119;
            this.lblHead.Text = "lblSchedule";
            // 
            // btnbCancel
            // 
            this.btnbCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnbCancel.BackgroundImage")));
            this.btnbCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnbCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnbCancel.ForeColor = System.Drawing.Color.White;
            this.btnbCancel.Location = new System.Drawing.Point(629, 425);
            this.btnbCancel.Margin = new System.Windows.Forms.Padding(4);
            this.btnbCancel.Name = "btnbCancel";
            this.btnbCancel.Size = new System.Drawing.Size(100, 34);
            this.btnbCancel.TabIndex = 118;
            this.btnbCancel.Text = "C&ancel";
            this.btnbCancel.UseVisualStyleBackColor = true;
            this.btnbCancel.Click += new System.EventHandler(this.btnbCancel_Click);
            // 
            // btnbOk
            // 
            this.btnbOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnbOk.BackgroundImage")));
            this.btnbOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnbOk.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnbOk.ForeColor = System.Drawing.Color.White;
            this.btnbOk.Location = new System.Drawing.Point(521, 425);
            this.btnbOk.Margin = new System.Windows.Forms.Padding(4);
            this.btnbOk.Name = "btnbOk";
            this.btnbOk.Size = new System.Drawing.Size(100, 34);
            this.btnbOk.TabIndex = 117;
            this.btnbOk.Text = "&Print";
            this.btnbOk.UseVisualStyleBackColor = true;
            this.btnbOk.Visible = false;
            this.btnbOk.Click += new System.EventHandler(this.btnbOk_Click);
            // 
            // GridBalance
            // 
            this.GridBalance.AllowEditing = false;
            this.GridBalance.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GridBalance.AutoGenerateColumns = false;
            this.GridBalance.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GridBalance.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridBalance.ColumnInfo = "7,0,0,0,0,105,Columns:5{Width:98;}\t6{Visible:False;}\t";
            this.GridBalance.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridBalance.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.GridBalance.Location = new System.Drawing.Point(3, 3);
            this.GridBalance.Name = "GridBalance";
            this.GridBalance.NewRowWatermark = "Click to add new row";
            this.GridBalance.Rows.Count = 4;
            this.GridBalance.Rows.DefaultSize = 21;
            this.GridBalance.Rows.Fixed = 4;
            this.GridBalance.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GridBalance.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GridBalance.ShowCellLabels = true;
            this.GridBalance.ShowCursor = true;
            this.GridBalance.Size = new System.Drawing.Size(1250, 565);
            this.GridBalance.StyleInfo = resources.GetString("GridBalance.StyleInfo");
            this.GridBalance.TabIndex = 433;
            this.GridBalance.Tree.LineColor = System.Drawing.Color.Black;
            this.GridBalance.Click += new System.EventHandler(this.GridBalance_Click);
            this.GridBalance.DoubleClick += new System.EventHandler(this.GridBalance_DoubleClick);
            this.GridBalance.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridBalance_KeyDown);
            // 
            // btnBalSchReport
            // 
            this.btnBalSchReport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBalSchReport.BackgroundImage")));
            this.btnBalSchReport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnBalSchReport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnBalSchReport.ForeColor = System.Drawing.Color.White;
            this.btnBalSchReport.Location = new System.Drawing.Point(545, 506);
            this.btnBalSchReport.Margin = new System.Windows.Forms.Padding(4);
            this.btnBalSchReport.Name = "btnBalSchReport";
            this.btnBalSchReport.Size = new System.Drawing.Size(100, 34);
            this.btnBalSchReport.TabIndex = 119;
            this.btnBalSchReport.Text = "&Sch. Report";
            this.btnBalSchReport.UseVisualStyleBackColor = true;
            this.btnBalSchReport.Visible = false;
            this.btnBalSchReport.Click += new System.EventHandler(this.btnBalSchReport_Click);
            // 
            // btnBalCancel
            // 
            this.btnBalCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBalCancel.BackgroundImage")));
            this.btnBalCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnBalCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnBalCancel.ForeColor = System.Drawing.Color.White;
            this.btnBalCancel.Location = new System.Drawing.Point(437, 506);
            this.btnBalCancel.Margin = new System.Windows.Forms.Padding(4);
            this.btnBalCancel.Name = "btnBalCancel";
            this.btnBalCancel.Size = new System.Drawing.Size(100, 34);
            this.btnBalCancel.TabIndex = 118;
            this.btnBalCancel.Text = "&Cancel";
            this.btnBalCancel.UseVisualStyleBackColor = true;
            this.btnBalCancel.Visible = false;
            // 
            // btnBalview
            // 
            this.btnBalview.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnBalview.BackgroundImage")));
            this.btnBalview.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnBalview.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnBalview.ForeColor = System.Drawing.Color.White;
            this.btnBalview.Location = new System.Drawing.Point(337, 506);
            this.btnBalview.Margin = new System.Windows.Forms.Padding(4);
            this.btnBalview.Name = "btnBalview";
            this.btnBalview.Size = new System.Drawing.Size(100, 34);
            this.btnBalview.TabIndex = 117;
            this.btnBalview.Text = "&View";
            this.btnBalview.UseVisualStyleBackColor = true;
            this.btnBalview.Visible = false;
            this.btnBalview.Click += new System.EventHandler(this.btnBalview_Click);
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Account Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // dataGridViewLinkColumn4
            // 
            this.dataGridViewLinkColumn4.HeaderText = "Account Code";
            this.dataGridViewLinkColumn4.Name = "dataGridViewLinkColumn4";
            this.dataGridViewLinkColumn4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewLinkColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // PrintPl
            // 
            this.PrintPl.BackgroundImage = global::ISMART.Properties.Resources.ButtonBackgroundImage;
            this.PrintPl.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.PrintPl.ForeColor = System.Drawing.Color.White;
            this.PrintPl.ImageAlign = System.Drawing.ContentAlignment.TopCenter;
            this.PrintPl.Location = new System.Drawing.Point(929, 26);
            this.PrintPl.Name = "PrintPl";
            this.PrintPl.Size = new System.Drawing.Size(136, 34);
            this.PrintPl.TabIndex = 6797;
            this.PrintPl.Text = "Print Profit && Loss";
            this.PrintPl.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.PrintPl.UseVisualStyleBackColor = true;
            this.PrintPl.Click += new System.EventHandler(this.PrintPl_Click);
            // 
            // PrintBalSheet
            // 
            this.PrintBalSheet.BackgroundImage = global::ISMART.Properties.Resources.ButtonBackgroundImage;
            this.PrintBalSheet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.PrintBalSheet.ForeColor = System.Drawing.Color.White;
            this.PrintBalSheet.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.PrintBalSheet.Location = new System.Drawing.Point(1068, 25);
            this.PrintBalSheet.Name = "PrintBalSheet";
            this.PrintBalSheet.Size = new System.Drawing.Size(139, 34);
            this.PrintBalSheet.TabIndex = 6798;
            this.PrintBalSheet.Text = "Print Balance Sheet";
            this.PrintBalSheet.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.PrintBalSheet.UseVisualStyleBackColor = true;
            this.PrintBalSheet.Click += new System.EventHandler(this.PrintBalSheet_Click);
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Account Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn5.Width = 350;
            // 
            // dataGridViewLinkColumn2
            // 
            this.dataGridViewLinkColumn2.HeaderText = "Schedule";
            this.dataGridViewLinkColumn2.Name = "dataGridViewLinkColumn2";
            this.dataGridViewLinkColumn2.ReadOnly = true;
            this.dataGridViewLinkColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewLinkColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewTextBoxColumn10
            // 
            this.dataGridViewTextBoxColumn10.HeaderText = "Account Name";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 350;
            // 
            // dataGridViewTextBoxColumn11
            // 
            this.dataGridViewTextBoxColumn11.HeaderText = "Schedule";
            this.dataGridViewTextBoxColumn11.Name = "dataGridViewTextBoxColumn11";
            this.dataGridViewTextBoxColumn11.ReadOnly = true;
            this.dataGridViewTextBoxColumn11.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn11.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmAuditBalanceSheet
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1264, 597);
            this.Controls.Add(this.tabControl1);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAuditBalanceSheet";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Audit Balance Sheet";
            this.TopMost = true;
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAuditBalanceSheet_FormClosing);
            this.Load += new System.EventHandler(this.FrmAuditBalanceSheet_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmAuditBalanceSheet_KeyPress);
            this.tabControl1.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.tabPage1.PerformLayout();
            this.pnlProfit.ResumeLayout(false);
            this.pnlProfit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPrdSch)).EndInit();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.tabPage2.ResumeLayout(false);
            this.pnlbalansheet.ResumeLayout(false);
            this.pnlbalansheet.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBalSch)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridBalance)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label LblEntryDate;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.TextBox TxtAccountingYear;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label Lblmandatory;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private DataGridViewEx GrdProfit;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewLinkColumn dataGridViewLinkColumn1;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn1;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private DataGridViewEx GrdAuditBalanceSheet;
        private System.Windows.Forms.DataGridViewTextBoxColumn SlNo;
       
        private System.Windows.Forms.DataGridViewLinkColumn Schedule;
        private TNumEditDataGridViewColumn AmountAtEndOfTheCurrentPeriod;
        private TNumEditDataGridViewColumn AmountAtEndOfThePreviousPeriod;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColourCode;
        private System.Windows.Forms.Panel pnlProfit;
        private DataGridViewEx GrdSchProfit;
        private System.Windows.Forms.Button btnPnlCancel;
        private System.Windows.Forms.Button btnOk;
        private System.Windows.Forms.DataGridViewLinkColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewLinkColumn2;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn3;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.Panel pnlbalansheet;
        private System.Windows.Forms.Button btnbCancel;
        private System.Windows.Forms.Button btnbOk;
        private DataGridViewEx grdbalancesheet;
        private System.Windows.Forms.DataGridViewLinkColumn dataGridViewLinkColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn5;
        private TNumEditDataGridViewColumn tNumEditDataGridViewColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.Button btnSchReport;
        private System.Windows.Forms.Button btnBalSchReport;
        private System.Windows.Forms.Button btnBalCancel;
        private System.Windows.Forms.Button btnBalview;
        private System.Windows.Forms.Label lblSchedule;
        private System.Windows.Forms.Label lblHead;
        private System.Windows.Forms.Label lblsch1;
        private System.Windows.Forms.Label lblhead1;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.TextBox txtAccYearN;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.C1FlexGrid GridBalance;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdTrial;
        private System.Windows.Forms.DataGridViewLinkColumn dataGridViewLinkColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn11;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdPrdSch;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdBalSch;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnSExport;
        private System.Windows.Forms.Button PrintBalSheet;
        private System.Windows.Forms.Button PrintPl;
    }
}