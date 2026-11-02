namespace SWOT_MFG
{
    partial class FrmInvoiceItemGraph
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInvoiceItemGraph));
            System.Windows.Forms.DataVisualization.Charting.ChartArea chartArea1 = new System.Windows.Forms.DataVisualization.Charting.ChartArea();
            System.Windows.Forms.DataVisualization.Charting.Legend legend1 = new System.Windows.Forms.DataVisualization.Charting.Legend();
            System.Windows.Forms.DataVisualization.Charting.Series series1 = new System.Windows.Forms.DataVisualization.Charting.Series();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkMonth = new System.Windows.Forms.CheckBox();
            this.CmbToMon = new System.Windows.Forms.ComboBox();
            this.CmbFromMon = new System.Windows.Forms.ComboBox();
            this.LblToMonth = new System.Windows.Forms.Label();
            this.LblFromMonth = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.lbltoDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.BtnView = new System.Windows.Forms.Button();
            this.txtRMName = new System.Windows.Forms.TextBox();
            this.button2 = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.button3 = new System.Windows.Forms.Button();
            this.txtRMCode = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.CmpYear = new System.Windows.Forms.ComboBox();
            this.chart1 = new System.Windows.Forms.DataVisualization.Charting.Chart();
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.ItemDetails = new System.Windows.Forms.GroupBox();
            this.button4 = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnClose = new System.Windows.Forms.Button();
            this.ChartDetails = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.ItemDetails.SuspendLayout();
            this.ChartDetails.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkMonth);
            this.groupBox1.Controls.Add(this.CmbToMon);
            this.groupBox1.Controls.Add(this.CmbFromMon);
            this.groupBox1.Controls.Add(this.LblToMonth);
            this.groupBox1.Controls.Add(this.LblFromMonth);
            this.groupBox1.Controls.Add(this.TxtCustName);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtCustCode);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.lbltoDate);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.BtnView);
            this.groupBox1.Controls.Add(this.txtRMName);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.txtRMCode);
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.CmpYear);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(2, -1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1268, 76);
            this.groupBox1.TabIndex = 11;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // ChkMonth
            // 
            this.ChkMonth.AutoSize = true;
            this.ChkMonth.Location = new System.Drawing.Point(600, 50);
            this.ChkMonth.Name = "ChkMonth";
            this.ChkMonth.Size = new System.Drawing.Size(80, 17);
            this.ChkMonth.TabIndex = 6821;
            this.ChkMonth.Text = "MonthWise";
            this.ChkMonth.UseVisualStyleBackColor = true;
            this.ChkMonth.CheckedChanged += new System.EventHandler(this.ChkMonth_CheckedChanged);
            // 
            // CmbToMon
            // 
            this.CmbToMon.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbToMon.FormattingEnabled = true;
            this.CmbToMon.Items.AddRange(new object[] {
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec",
            "Jan",
            "Feb",
            "Mar"});
            this.CmbToMon.Location = new System.Drawing.Point(938, 20);
            this.CmbToMon.Name = "CmbToMon";
            this.CmbToMon.Size = new System.Drawing.Size(105, 21);
            this.CmbToMon.TabIndex = 6820;
            // 
            // CmbFromMon
            // 
            this.CmbFromMon.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFromMon.FormattingEnabled = true;
            this.CmbFromMon.Items.AddRange(new object[] {
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec",
            "Jan",
            "Feb",
            "Mar"});
            this.CmbFromMon.Location = new System.Drawing.Point(765, 20);
            this.CmbFromMon.Name = "CmbFromMon";
            this.CmbFromMon.Size = new System.Drawing.Size(105, 21);
            this.CmbFromMon.TabIndex = 6819;
            // 
            // LblToMonth
            // 
            this.LblToMonth.AutoSize = true;
            this.LblToMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToMonth.Location = new System.Drawing.Point(876, 24);
            this.LblToMonth.Name = "LblToMonth";
            this.LblToMonth.Size = new System.Drawing.Size(65, 15);
            this.LblToMonth.TabIndex = 6818;
            this.LblToMonth.Text = "To Month :";
            // 
            // LblFromMonth
            // 
            this.LblFromMonth.AutoSize = true;
            this.LblFromMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromMonth.Location = new System.Drawing.Point(679, 24);
            this.LblFromMonth.Name = "LblFromMonth";
            this.LblFromMonth.Size = new System.Drawing.Size(80, 15);
            this.LblFromMonth.TabIndex = 6817;
            this.LblFromMonth.Text = "From Month :";
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(209, 47);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(214, 21);
            this.TxtCustName.TabIndex = 6815;
            this.TxtCustName.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(5, 50);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(95, 15);
            this.label4.TabIndex = 6816;
            this.label4.Text = "Customer Code :";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.AcceptsReturn = true;
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(100, 47);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(109, 21);
            this.TxtCustCode.TabIndex = 6814;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(1025, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 20);
            this.DTP2.TabIndex = 6813;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(849, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 20);
            this.DTP1.TabIndex = 6812;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // lbltoDate
            // 
            this.lbltoDate.AutoSize = true;
            this.lbltoDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltoDate.Location = new System.Drawing.Point(876, 22);
            this.lbltoDate.Name = "lbltoDate";
            this.lbltoDate.Size = new System.Drawing.Size(56, 15);
            this.lbltoDate.TabIndex = 6811;
            this.lbltoDate.Text = "To Date :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(688, 23);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(71, 15);
            this.LblFromDate.TabIndex = 6810;
            this.LblFromDate.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(937, 20);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 6809;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(762, 20);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 6808;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // BtnView
            // 
            this.BtnView.Image = ((System.Drawing.Image)(resources.GetObject("BtnView.Image")));
            this.BtnView.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnView.Location = new System.Drawing.Point(1193, 16);
            this.BtnView.Name = "BtnView";
            this.BtnView.Size = new System.Drawing.Size(66, 35);
            this.BtnView.TabIndex = 6807;
            this.BtnView.Text = "View";
            this.BtnView.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnView.UseVisualStyleBackColor = true;
            this.BtnView.Click += new System.EventHandler(this.BtnView_Click);
            // 
            // txtRMName
            // 
            this.txtRMName.AcceptsReturn = true;
            this.txtRMName.BackColor = System.Drawing.Color.LightGray;
            this.txtRMName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRMName.Enabled = false;
            this.txtRMName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRMName.Location = new System.Drawing.Point(209, 19);
            this.txtRMName.Name = "txtRMName";
            this.txtRMName.ReadOnly = true;
            this.txtRMName.Size = new System.Drawing.Size(214, 21);
            this.txtRMName.TabIndex = 109;
            this.txtRMName.Tag = "";
            this.txtRMName.DoubleClick += new System.EventHandler(this.txtRMName_DoubleClick);
            this.txtRMName.Enter += new System.EventHandler(this.txtRMName_Enter);
            this.txtRMName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtRMName_KeyDown);
            this.txtRMName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtRMName_KeyPress);
            this.txtRMName.KeyUp += new System.Windows.Forms.KeyEventHandler(this.txtRMName_KeyUp);
            this.txtRMName.Leave += new System.EventHandler(this.txtRMName_Leave);
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(891, 40);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(41, 19);
            this.button2.TabIndex = 6792;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Visible = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(425, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(79, 15);
            this.label3.TabIndex = 6806;
            this.label3.Text = "Report Type :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(30, 22);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(67, 15);
            this.label8.TabIndex = 110;
            this.label8.Text = "Item Code :";
            // 
            // button3
            // 
            this.button3.Image = ((System.Drawing.Image)(resources.GetObject("button3.Image")));
            this.button3.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button3.Location = new System.Drawing.Point(1120, 16);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 9;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // txtRMCode
            // 
            this.txtRMCode.AcceptsReturn = true;
            this.txtRMCode.BackColor = System.Drawing.Color.White;
            this.txtRMCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRMCode.Location = new System.Drawing.Point(100, 19);
            this.txtRMCode.Name = "txtRMCode";
            this.txtRMCode.Size = new System.Drawing.Size(109, 21);
            this.txtRMCode.TabIndex = 1;
            this.txtRMCode.Tag = "";
            this.txtRMCode.DoubleClick += new System.EventHandler(this.txtRMCode_DoubleClick);
            this.txtRMCode.Enter += new System.EventHandler(this.txtRMCode_Enter);
            this.txtRMCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtRMCode_KeyDown);
            this.txtRMCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtRMCode_KeyPress);
            this.txtRMCode.KeyUp += new System.Windows.Forms.KeyEventHandler(this.txtRMCode_KeyUp);
            this.txtRMCode.Leave += new System.EventHandler(this.txtRMCode_Leave);
            // 
            // button1
            // 
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button1.Location = new System.Drawing.Point(1047, 16);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(67, 35);
            this.button1.TabIndex = 7;
            this.button1.Text = "Action";
            this.button1.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // CmpYear
            // 
            this.CmpYear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmpYear.FormattingEnabled = true;
            this.CmpYear.Items.AddRange(new object[] {
            "Based on Quantity",
            "Based on Value"});
            this.CmpYear.Location = new System.Drawing.Point(509, 18);
            this.CmpYear.Name = "CmpYear";
            this.CmpYear.Size = new System.Drawing.Size(159, 21);
            this.CmpYear.TabIndex = 6805;
            this.CmpYear.SelectedIndexChanged += new System.EventHandler(this.CmpYear_SelectedIndexChanged);
            this.CmpYear.SelectedValueChanged += new System.EventHandler(this.CmpYear_SelectedValueChanged);
            // 
            // chart1
            // 
            this.chart1.BorderlineColor = System.Drawing.Color.Purple;
            this.chart1.BorderlineDashStyle = System.Windows.Forms.DataVisualization.Charting.ChartDashStyle.Solid;
            this.chart1.BorderlineWidth = 5;
            chartArea1.Name = "ChartArea1";
            this.chart1.ChartAreas.Add(chartArea1);
            legend1.Enabled = false;
            legend1.Name = "Legend1";
            this.chart1.Legends.Add(legend1);
            this.chart1.Location = new System.Drawing.Point(9, 13);
            this.chart1.Name = "chart1";
            this.chart1.Palette = System.Windows.Forms.DataVisualization.Charting.ChartColorPalette.SeaGreen;
            series1.ChartArea = "ChartArea1";
            series1.Font = new System.Drawing.Font("Microsoft Sans Serif", 6.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            series1.Legend = "Legend1";
            series1.Name = "Series1";
            this.chart1.Series.Add(series1);
            this.chart1.Size = new System.Drawing.Size(1253, 494);
            this.chart1.TabIndex = 12;
            this.chart1.Text = "chart1";
            this.chart1.MouseMove += new System.Windows.Forms.MouseEventHandler(this.chart1_MouseMove);
            // 
            // GrdSummary
            // 
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.LightGoldenrodYellow;
            this.GrdSummary.BackColorBkg = System.Drawing.Color.White;
            this.GrdSummary.BackColorFixed = System.Drawing.SystemColors.HotTrack;
            this.GrdSummary.BackColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 4;
            this.GrdSummary.ColumnInfo = "4,1,0,0,0,100,Columns:1{Width:150;}\t2{Width:250;}\t3{Width:150;}\t";
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.White;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.GrdSummary.GridColor = System.Drawing.Color.Black;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(40, 64);
            this.GrdSummary.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictColumns;
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(590, 416);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 447;
            this.GrdSummary.TabStop = false;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdSummary.Click += new System.EventHandler(this.GrdSummary_Click);
            // 
            // ItemDetails
            // 
            this.ItemDetails.BackColor = System.Drawing.Color.LightSalmon;
            this.ItemDetails.Controls.Add(this.button4);
            this.ItemDetails.Controls.Add(this.label1);
            this.ItemDetails.Controls.Add(this.BtnClose);
            this.ItemDetails.Controls.Add(this.GrdSummary);
            this.ItemDetails.Location = new System.Drawing.Point(307, 89);
            this.ItemDetails.Name = "ItemDetails";
            this.ItemDetails.Size = new System.Drawing.Size(658, 490);
            this.ItemDetails.TabIndex = 448;
            this.ItemDetails.TabStop = false;
            // 
            // button4
            // 
            this.button4.Image = ((System.Drawing.Image)(resources.GetObject("button4.Image")));
            this.button4.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button4.Location = new System.Drawing.Point(499, 25);
            this.button4.Name = "button4";
            this.button4.Size = new System.Drawing.Size(66, 35);
            this.button4.TabIndex = 6832;
            this.button4.Text = "Export";
            this.button4.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button4.UseVisualStyleBackColor = true;
            this.button4.Click += new System.EventHandler(this.button4_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(45, 37);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(117, 23);
            this.label1.TabIndex = 6815;
            this.label1.Text = "ITEM DETAILS";
            // 
            // BtnClose
            // 
            this.BtnClose.Image = ((System.Drawing.Image)(resources.GetObject("BtnClose.Image")));
            this.BtnClose.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnClose.Location = new System.Drawing.Point(605, 34);
            this.BtnClose.Name = "BtnClose";
            this.BtnClose.Size = new System.Drawing.Size(25, 29);
            this.BtnClose.TabIndex = 6814;
            this.BtnClose.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnClose.UseVisualStyleBackColor = true;
            this.BtnClose.Click += new System.EventHandler(this.BtnClose_Click);
            // 
            // ChartDetails
            // 
            this.ChartDetails.Controls.Add(this.chart1);
            this.ChartDetails.Location = new System.Drawing.Point(2, 76);
            this.ChartDetails.Name = "ChartDetails";
            this.ChartDetails.Size = new System.Drawing.Size(1268, 513);
            this.ChartDetails.TabIndex = 449;
            this.ChartDetails.TabStop = false;
            // 
            // FrmInvoiceItemGraph
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1273, 591);
            this.Controls.Add(this.ChartDetails);
            this.Controls.Add(this.ItemDetails);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInvoiceItemGraph";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Invoice Item Graph";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInvoiceItemGraph_FormClosing);
            this.Load += new System.EventHandler(this.RMPrice1_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ItemDetails.ResumeLayout(false);
            this.ItemDetails.PerformLayout();
            this.ChartDetails.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.TextBox txtRMName;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txtRMCode;
        private System.Windows.Forms.DataVisualization.Charting.Chart chart1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmpYear;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        private System.Windows.Forms.Button BtnView;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label lbltoDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.GroupBox ItemDetails;
        private System.Windows.Forms.Button BtnClose;
        private System.Windows.Forms.GroupBox ChartDetails;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label LblFromMonth;
        private System.Windows.Forms.CheckBox ChkMonth;
        private System.Windows.Forms.ComboBox CmbToMon;
        private System.Windows.Forms.ComboBox CmbFromMon;
        private System.Windows.Forms.Label LblToMonth;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button4;
    }
}