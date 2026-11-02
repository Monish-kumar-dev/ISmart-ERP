namespace SWOT_MFG
{
    partial class FrmScrapApp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmScrapApp));
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtlocationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.lblhelp = new System.Windows.Forms.Label();
            this.lblEntryNo = new System.Windows.Forms.Label();
            this.lblEntryDate = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.lblPrepBy = new System.Windows.Forms.Label();
            this.TxtPrepBy = new System.Windows.Forms.TextBox();
            this.GrdScrapApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.lblhelp2 = new System.Windows.Forms.Label();
            this.lblTransType = new System.Windows.Forms.Label();
            this.CmbTransType = new System.Windows.Forms.ComboBox();
            this.BtnReport = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.textBox3 = new System.Windows.Forms.TextBox();
            this.textBox4 = new System.Windows.Forms.TextBox();
            this.textBox5 = new System.Windows.Forms.TextBox();
            this.textBox6 = new System.Windows.Forms.TextBox();
            this.textBox7 = new System.Windows.Forms.TextBox();
            this.textBox8 = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TblControl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.Edit = new System.Windows.Forms.TabPage();
            this.btnshowall = new System.Windows.Forms.Button();
            this.groupBox12 = new System.Windows.Forms.GroupBox();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label53 = new System.Windows.Forms.Label();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.GrdSSuppEnq = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label10 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtSProduct = new System.Windows.Forms.TextBox();
            this.label14 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdScrapApp)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TblControl.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            this.groupBox12.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSuppEnq)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.Black;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(571, 443);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(117, 39);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.Black;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(860, 21);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 8;
            this.BtnGet.Text = "&Process";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.Black;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(943, 21);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 10;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtlocationCode
            // 
            this.TxtlocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtlocationCode.Location = new System.Drawing.Point(97, 25);
            this.TxtlocationCode.Name = "TxtlocationCode";
            this.TxtlocationCode.Size = new System.Drawing.Size(84, 21);
            this.TxtlocationCode.TabIndex = 11;
            this.TxtlocationCode.TextChanged += new System.EventHandler(this.TxtlocationCode_TextChanged);
            this.TxtlocationCode.DoubleClick += new System.EventHandler(this.TxtlocationCode_DoubleClick);
            this.TxtlocationCode.Enter += new System.EventHandler(this.TxtlocationCode_Enter);
            this.TxtlocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtlocationCode_KeyDown);
            this.TxtlocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtlocationCode_KeyPress);
            this.TxtlocationCode.Leave += new System.EventHandler(this.TxtlocationCode_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(34, 28);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 15);
            this.label2.TabIndex = 12;
            this.label2.Text = "Location :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Location = new System.Drawing.Point(180, 25);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(137, 21);
            this.TxtLocationName.TabIndex = 15;
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.Enter += new System.EventHandler(this.TxtLocationName_Enter);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            this.TxtLocationName.Leave += new System.EventHandler(this.TxtLocationName_Leave);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.BackColor = System.Drawing.Color.Transparent;
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(320, 28);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(58, 15);
            this.lblhelp.TabIndex = 161;
            this.lblhelp.Text = "Press F1 ";
            this.lblhelp.Visible = false;
            // 
            // lblEntryNo
            // 
            this.lblEntryNo.AutoSize = true;
            this.lblEntryNo.Location = new System.Drawing.Point(35, 55);
            this.lblEntryNo.Name = "lblEntryNo";
            this.lblEntryNo.Size = new System.Drawing.Size(59, 15);
            this.lblEntryNo.TabIndex = 163;
            this.lblEntryNo.Text = "Entry No :";
            // 
            // lblEntryDate
            // 
            this.lblEntryDate.AutoSize = true;
            this.lblEntryDate.Location = new System.Drawing.Point(565, 55);
            this.lblEntryDate.Name = "lblEntryDate";
            this.lblEntryDate.Size = new System.Drawing.Size(69, 15);
            this.lblEntryDate.TabIndex = 164;
            this.lblEntryDate.Text = "Entry Date :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Location = new System.Drawing.Point(97, 52);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(84, 21);
            this.TxtEntryNo.TabIndex = 165;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Location = new System.Drawing.Point(180, 52);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(100, 21);
            this.TxtAccYear.TabIndex = 166;
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Location = new System.Drawing.Point(637, 52);
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.Size = new System.Drawing.Size(100, 21);
            this.TxtEntryDate.TabIndex = 167;
            this.TxtEntryDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntryDate_KeyPress);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(736, 52);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 21);
            this.DTP1.TabIndex = 168;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // lblPrepBy
            // 
            this.lblPrepBy.AutoSize = true;
            this.lblPrepBy.Location = new System.Drawing.Point(41, 453);
            this.lblPrepBy.Name = "lblPrepBy";
            this.lblPrepBy.Size = new System.Drawing.Size(80, 15);
            this.lblPrepBy.TabIndex = 432;
            this.lblPrepBy.Text = "Prepared By :";
            // 
            // TxtPrepBy
            // 
            this.TxtPrepBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrepBy.Location = new System.Drawing.Point(124, 450);
            this.TxtPrepBy.Name = "TxtPrepBy";
            this.TxtPrepBy.Size = new System.Drawing.Size(159, 21);
            this.TxtPrepBy.TabIndex = 433;
            this.TxtPrepBy.Tag = "S Prepared By";
            this.TxtPrepBy.DoubleClick += new System.EventHandler(this.TxtPrepBy_DoubleClick);
            this.TxtPrepBy.Enter += new System.EventHandler(this.TxtPrepBy_Enter);
            this.TxtPrepBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPrepBy_KeyDown);
            this.TxtPrepBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPrepBy_KeyPress);
            this.TxtPrepBy.Leave += new System.EventHandler(this.TxtPrepBy_Leave);
            // 
            // GrdScrapApp
            // 
            this.GrdScrapApp.AccessibleRole = System.Windows.Forms.AccessibleRole.Cursor;
            this.GrdScrapApp.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdScrapApp.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdScrapApp.AutoGenerateColumns = false;
            this.GrdScrapApp.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdScrapApp.BackColor = System.Drawing.Color.White;
            this.GrdScrapApp.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdScrapApp.ColumnInfo = "17,0,0,0,0,105,Columns:";
            this.GrdScrapApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdScrapApp.ForeColor = System.Drawing.Color.Black;
            this.GrdScrapApp.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdScrapApp.Location = new System.Drawing.Point(7, 85);
            this.GrdScrapApp.Name = "GrdScrapApp";
            this.GrdScrapApp.NewRowWatermark = "Click to add new row";
            this.GrdScrapApp.Rows.Count = 5;
            this.GrdScrapApp.Rows.DefaultSize = 19;
            this.GrdScrapApp.Rows.Fixed = 5;
            this.GrdScrapApp.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdScrapApp.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdScrapApp.ShowCellLabels = true;
            this.GrdScrapApp.ShowCursor = true;
            this.GrdScrapApp.Size = new System.Drawing.Size(1142, 345);
            this.GrdScrapApp.StyleInfo = resources.GetString("GrdScrapApp.StyleInfo");
            this.GrdScrapApp.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdScrapApp.TabIndex = 434;
            this.GrdScrapApp.TabStop = false;
            this.GrdScrapApp.Tag = "SSSSONOOOOOOSSOOSO";
            this.GrdScrapApp.Tree.LineColor = System.Drawing.Color.Black;
            this.GrdScrapApp.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdScrapApp_AfterEdit);
            this.GrdScrapApp.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdScrapApp_SetupEditor);
            this.GrdScrapApp.Click += new System.EventHandler(this.GrdScrapApp_Click);
            this.GrdScrapApp.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdScrapApp_KeyDown);
            this.GrdScrapApp.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdScrapApp_KeyPress);
            this.GrdScrapApp.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.GrdScrapApp_MouseDoubleClick);
            // 
            // lblhelp2
            // 
            this.lblhelp2.AutoSize = true;
            this.lblhelp2.BackColor = System.Drawing.Color.Transparent;
            this.lblhelp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp2.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp2.Location = new System.Drawing.Point(286, 453);
            this.lblhelp2.Name = "lblhelp2";
            this.lblhelp2.Size = new System.Drawing.Size(58, 15);
            this.lblhelp2.TabIndex = 435;
            this.lblhelp2.Text = "Press F1 ";
            this.lblhelp2.Visible = false;
            // 
            // lblTransType
            // 
            this.lblTransType.AutoSize = true;
            this.lblTransType.Location = new System.Drawing.Point(528, 28);
            this.lblTransType.Name = "lblTransType";
            this.lblTransType.Size = new System.Drawing.Size(106, 15);
            this.lblTransType.TabIndex = 436;
            this.lblTransType.Text = "Transaction Type :";
            // 
            // CmbTransType
            // 
            this.CmbTransType.BackColor = System.Drawing.Color.White;
            this.CmbTransType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTransType.FormattingEnabled = true;
            this.CmbTransType.Items.AddRange(new object[] {
            "SubContractor Inspection",
            "Material Return Inspection",
            "Sales Return Inspection",
            "SubContractor GRN",
            "Shearing Production Entry",
            "Inprocess",
            "Final Inspection",
            "Production Entry"});
            this.CmbTransType.Location = new System.Drawing.Point(637, 25);
            this.CmbTransType.Name = "CmbTransType";
            this.CmbTransType.Size = new System.Drawing.Size(179, 23);
            this.CmbTransType.TabIndex = 437;
            // 
            // BtnReport
            // 
            this.BtnReport.BackColor = System.Drawing.Color.Black;
            this.BtnReport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnReport.BackgroundImage")));
            this.BtnReport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnReport.ForeColor = System.Drawing.Color.White;
            this.BtnReport.Location = new System.Drawing.Point(1027, 21);
            this.BtnReport.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnReport.Name = "BtnReport";
            this.BtnReport.Size = new System.Drawing.Size(75, 30);
            this.BtnReport.TabIndex = 438;
            this.BtnReport.Text = "&Report";
            this.BtnReport.UseVisualStyleBackColor = false;
            this.BtnReport.Click += new System.EventHandler(this.BtnReport_Click);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(687, 242);
            this.textBox1.MaxLength = 15;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 21);
            this.textBox1.TabIndex = 6659;
            this.textBox1.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.textBox1.Validated += new System.EventHandler(this.textBox1_Validated);
            // 
            // textBox2
            // 
            this.textBox2.Location = new System.Drawing.Point(687, 265);
            this.textBox2.MaxLength = 15;
            this.textBox2.Name = "textBox2";
            this.textBox2.Size = new System.Drawing.Size(100, 21);
            this.textBox2.TabIndex = 6660;
            this.textBox2.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox2.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox2_KeyPress);
            // 
            // textBox3
            // 
            this.textBox3.Location = new System.Drawing.Point(792, 244);
            this.textBox3.MaxLength = 15;
            this.textBox3.Name = "textBox3";
            this.textBox3.Size = new System.Drawing.Size(100, 21);
            this.textBox3.TabIndex = 6661;
            this.textBox3.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox3.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox3_KeyPress);
            // 
            // textBox4
            // 
            this.textBox4.Location = new System.Drawing.Point(792, 265);
            this.textBox4.MaxLength = 15;
            this.textBox4.Name = "textBox4";
            this.textBox4.Size = new System.Drawing.Size(100, 21);
            this.textBox4.TabIndex = 6662;
            this.textBox4.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox4.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox4_KeyPress);
            // 
            // textBox5
            // 
            this.textBox5.Location = new System.Drawing.Point(898, 242);
            this.textBox5.MaxLength = 15;
            this.textBox5.Name = "textBox5";
            this.textBox5.Size = new System.Drawing.Size(100, 21);
            this.textBox5.TabIndex = 6663;
            this.textBox5.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox5.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox5_KeyPress);
            // 
            // textBox6
            // 
            this.textBox6.Location = new System.Drawing.Point(898, 265);
            this.textBox6.MaxLength = 15;
            this.textBox6.Name = "textBox6";
            this.textBox6.Size = new System.Drawing.Size(100, 21);
            this.textBox6.TabIndex = 6664;
            this.textBox6.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox6.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox6_KeyPress);
            // 
            // textBox7
            // 
            this.textBox7.Location = new System.Drawing.Point(1004, 242);
            this.textBox7.MaxLength = 15;
            this.textBox7.Name = "textBox7";
            this.textBox7.Size = new System.Drawing.Size(100, 21);
            this.textBox7.TabIndex = 6665;
            this.textBox7.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox7.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox7_KeyPress);
            // 
            // textBox8
            // 
            this.textBox8.Location = new System.Drawing.Point(1004, 269);
            this.textBox8.MaxLength = 15;
            this.textBox8.Name = "textBox8";
            this.textBox8.Size = new System.Drawing.Size(100, 21);
            this.textBox8.TabIndex = 6666;
            this.textBox8.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.textBox8.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox8_KeyPress);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.Black;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(454, 443);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(117, 39);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.GrdScrapApp);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.textBox8);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.textBox7);
            this.groupBox1.Controls.Add(this.BtnGet);
            this.groupBox1.Controls.Add(this.textBox6);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.textBox5);
            this.groupBox1.Controls.Add(this.TxtlocationCode);
            this.groupBox1.Controls.Add(this.textBox4);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.textBox3);
            this.groupBox1.Controls.Add(this.lblhelp);
            this.groupBox1.Controls.Add(this.textBox2);
            this.groupBox1.Controls.Add(this.lblEntryNo);
            this.groupBox1.Controls.Add(this.textBox1);
            this.groupBox1.Controls.Add(this.lblEntryDate);
            this.groupBox1.Controls.Add(this.BtnReport);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.CmbTransType);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.lblTransType);
            this.groupBox1.Controls.Add(this.TxtEntryDate);
            this.groupBox1.Controls.Add(this.lblhelp2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtPrepBy);
            this.groupBox1.Controls.Add(this.lblPrepBy);
            this.groupBox1.Location = new System.Drawing.Point(6, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1159, 499);
            this.groupBox1.TabIndex = 6667;
            this.groupBox1.TabStop = false;
            // 
            // TblControl
            // 
            this.TblControl.Controls.Add(this.Add);
            this.TblControl.Controls.Add(this.Edit);
            this.TblControl.Location = new System.Drawing.Point(3, 2);
            this.TblControl.Name = "TblControl";
            this.TblControl.SelectedIndex = 0;
            this.TblControl.Size = new System.Drawing.Size(1169, 552);
            this.TblControl.TabIndex = 6667;
            this.TblControl.SelectedIndexChanged += new System.EventHandler(this.TblControl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1161, 524);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.btnshowall);
            this.Edit.Controls.Add(this.groupBox12);
            this.Edit.Controls.Add(this.GrdSSuppEnq);
            this.Edit.Controls.Add(this.label10);
            this.Edit.Controls.Add(this.label13);
            this.Edit.Controls.Add(this.TxtSProduct);
            this.Edit.Controls.Add(this.label14);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1161, 524);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // btnshowall
            // 
            this.btnshowall.BackColor = System.Drawing.Color.Black;
            this.btnshowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnshowall.BackgroundImage")));
            this.btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnshowall.ForeColor = System.Drawing.Color.White;
            this.btnshowall.Location = new System.Drawing.Point(627, 38);
            this.btnshowall.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.btnshowall.Name = "btnshowall";
            this.btnshowall.Size = new System.Drawing.Size(117, 30);
            this.btnshowall.TabIndex = 6782;
            this.btnshowall.Text = "Show &All";
            this.btnshowall.UseVisualStyleBackColor = false;
            this.btnshowall.Click += new System.EventHandler(this.btnshowall_Click);
            // 
            // groupBox12
            // 
            this.groupBox12.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox12.Controls.Add(this.CmbPageSize);
            this.groupBox12.Controls.Add(this.label53);
            this.groupBox12.Controls.Add(this.Page);
            this.groupBox12.Controls.Add(this.BtnPrevious);
            this.groupBox12.Controls.Add(this.BtnFirst);
            this.groupBox12.Controls.Add(this.BtnNext);
            this.groupBox12.Controls.Add(this.BtnLast);
            this.groupBox12.Controls.Add(this.BtnGo);
            this.groupBox12.Controls.Add(this.TxtPageNo);
            this.groupBox12.Controls.Add(this.lblPageDesc);
            this.groupBox12.Location = new System.Drawing.Point(158, 458);
            this.groupBox12.Name = "groupBox12";
            this.groupBox12.Size = new System.Drawing.Size(832, 51);
            this.groupBox12.TabIndex = 6781;
            this.groupBox12.TabStop = false;
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(719, 18);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(51, 23);
            this.CmbPageSize.TabIndex = 6776;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label53
            // 
            this.label53.AutoSize = true;
            this.label53.Location = new System.Drawing.Point(649, 22);
            this.label53.Name = "label53";
            this.label53.Size = new System.Drawing.Size(69, 15);
            this.label53.TabIndex = 6777;
            this.label53.Text = "Page Size :";
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(154, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 18);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 21);
            this.BtnPrevious.TabIndex = 9;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(32, 18);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 21);
            this.BtnFirst.TabIndex = 10;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 18);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 21);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 18);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 21);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(239, 18);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 21);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(122, 19);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(31, 21);
            this.TxtPageNo.TabIndex = 13;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // GrdSSuppEnq
            // 
            this.GrdSSuppEnq.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdSSuppEnq.AutoGenerateColumns = false;
            this.GrdSSuppEnq.ColumnInfo = resources.GetString("GrdSSuppEnq.ColumnInfo");
            this.GrdSSuppEnq.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSSuppEnq.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdSSuppEnq.Location = new System.Drawing.Point(36, 85);
            this.GrdSSuppEnq.MinimumSize = new System.Drawing.Size(538, 50);
            this.GrdSSuppEnq.Name = "GrdSSuppEnq";
            this.GrdSSuppEnq.Rows.Count = 2;
            this.GrdSSuppEnq.Rows.DefaultSize = 20;
            this.GrdSSuppEnq.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdSSuppEnq.Size = new System.Drawing.Size(1092, 364);
            this.GrdSSuppEnq.StyleInfo = resources.GetString("GrdSSuppEnq.StyleInfo");
            this.GrdSSuppEnq.TabIndex = 71;
            this.GrdSSuppEnq.TabStop = false;
            this.GrdSSuppEnq.Click += new System.EventHandler(this.GrdSSuppEnq_Click);
            this.GrdSSuppEnq.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdSSuppEnq_MouseClick);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(470, 49);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(105, 15);
            this.label10.TabIndex = 70;
            this.label10.Text = "Press F1 For Help";
            this.label10.Visible = false;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(454, 49);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(12, 15);
            this.label13.TabIndex = 68;
            this.label13.Text = "*";
            // 
            // TxtSProduct
            // 
            this.TxtSProduct.BackColor = System.Drawing.Color.White;
            this.TxtSProduct.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSProduct.Location = new System.Drawing.Point(206, 47);
            this.TxtSProduct.Name = "TxtSProduct";
            this.TxtSProduct.Size = new System.Drawing.Size(244, 21);
            this.TxtSProduct.TabIndex = 67;
            this.TxtSProduct.Tag = "";
            this.TxtSProduct.TextChanged += new System.EventHandler(this.TxtSProduct_TextChanged);
            this.TxtSProduct.DoubleClick += new System.EventHandler(this.TxtSProduct_DoubleClick);
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(142, 50);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(59, 15);
            this.label14.TabIndex = 69;
            this.label14.Text = "Entry No :";
            // 
            // FrmScrapApp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1184, 551);
            this.Controls.Add(this.TblControl);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmScrapApp";
            this.Text = "Scrap Approval";
            this.Load += new System.EventHandler(this.FrmScrapApp_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdScrapApp)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TblControl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox12.ResumeLayout(false);
            this.groupBox12.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSSuppEnq)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtlocationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.Label lblEntryNo;
        private System.Windows.Forms.Label lblEntryDate;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label lblPrepBy;
        private System.Windows.Forms.TextBox TxtPrepBy;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdScrapApp;
        private System.Windows.Forms.Label lblhelp2;
        private System.Windows.Forms.Label lblTransType;
        private System.Windows.Forms.ComboBox CmbTransType;
        private System.Windows.Forms.Button BtnReport;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.TextBox textBox3;
        private System.Windows.Forms.TextBox textBox4;
        private System.Windows.Forms.TextBox textBox5;
        private System.Windows.Forms.TextBox textBox6;
        private System.Windows.Forms.TextBox textBox7;
        private System.Windows.Forms.TextBox textBox8;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TabControl TblControl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtSProduct;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.GroupBox groupBox12;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label53;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.Button btnshowall;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSSuppEnq;
    }
}