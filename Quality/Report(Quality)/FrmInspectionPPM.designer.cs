namespace SWOT_MFG
{
    partial class FrmInspectionPPM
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
            System.Windows.Forms.DataVisualization.Charting.ChartArea chartArea3 = new System.Windows.Forms.DataVisualization.Charting.ChartArea();
            System.Windows.Forms.DataVisualization.Charting.Legend legend3 = new System.Windows.Forms.DataVisualization.Charting.Legend();
            System.Windows.Forms.DataVisualization.Charting.Series series3 = new System.Windows.Forms.DataVisualization.Charting.Series();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInspectionPPM));
            this.chart1 = new System.Windows.Forms.DataVisualization.Charting.Chart();
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.ItemDetails = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnClose = new System.Windows.Forms.Button();
            this.ChartDetails = new System.Windows.Forms.GroupBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.lbltoDate = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.CmbSup = new System.Windows.Forms.ComboBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.CmbSC = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.CmpYear = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbTop = new System.Windows.Forms.ComboBox();
            this.BtnView = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtSubGroupName = new System.Windows.Forms.TextBox();
            this.TxtMainGroupName = new System.Windows.Forms.TextBox();
            this.TxtMainGroupCode = new System.Windows.Forms.TextBox();
            this.TxtSubGroupCode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.ItemDetails.SuspendLayout();
            this.ChartDetails.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // chart1
            // 
            this.chart1.BorderlineColor = System.Drawing.Color.Purple;
            this.chart1.BorderlineDashStyle = System.Windows.Forms.DataVisualization.Charting.ChartDashStyle.Solid;
            this.chart1.BorderlineWidth = 5;
            chartArea3.Name = "ChartArea1";
            this.chart1.ChartAreas.Add(chartArea3);
            legend3.Enabled = false;
            legend3.Name = "Legend1";
            this.chart1.Legends.Add(legend3);
            this.chart1.Location = new System.Drawing.Point(9, 13);
            this.chart1.Name = "chart1";
            this.chart1.Palette = System.Windows.Forms.DataVisualization.Charting.ChartColorPalette.SeaGreen;
            series3.ChartArea = "ChartArea1";
            series3.Font = new System.Drawing.Font("Microsoft Sans Serif", 6.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            series3.Legend = "Legend1";
            series3.Name = "Series1";
            this.chart1.Series.Add(series3);
            this.chart1.Size = new System.Drawing.Size(1253, 514);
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
            this.GrdSummary.Cols = 6;
            this.GrdSummary.ColumnInfo = "6,1,0,0,0,100,Columns:1{Width:150;}\t2{Width:250;}\t3{Width:100;}\t4{Width:100;}\t5{W" +
    "idth:100;}\t";
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.White;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.GhostWhite;
            this.GrdSummary.GridColor = System.Drawing.Color.Black;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(40, 47);
            this.GrdSummary.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictColumns;
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(738, 392);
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
            this.ItemDetails.Controls.Add(this.label1);
            this.ItemDetails.Controls.Add(this.BtnClose);
            this.ItemDetails.Controls.Add(this.GrdSummary);
            this.ItemDetails.Location = new System.Drawing.Point(229, 89);
            this.ItemDetails.Name = "ItemDetails";
            this.ItemDetails.Size = new System.Drawing.Size(815, 470);
            this.ItemDetails.TabIndex = 448;
            this.ItemDetails.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(39, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(86, 23);
            this.label1.TabIndex = 6815;
            this.label1.Text = "TOP PART";
            // 
            // BtnClose
            // 
            this.BtnClose.Image = ((System.Drawing.Image)(resources.GetObject("BtnClose.Image")));
            this.BtnClose.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnClose.Location = new System.Drawing.Point(748, 17);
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
            this.ChartDetails.Location = new System.Drawing.Point(2, 60);
            this.ChartDetails.Name = "ChartDetails";
            this.ChartDetails.Size = new System.Drawing.Size(1268, 525);
            this.ChartDetails.TabIndex = 449;
            this.ChartDetails.TabStop = false;
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(79, 20);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 6808;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(250, 20);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(107, 21);
            this.TxtTo.TabIndex = 6809;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(7, 22);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(71, 15);
            this.LblFromDate.TabIndex = 6810;
            this.LblFromDate.Text = "From Date :";
            // 
            // lbltoDate
            // 
            this.lbltoDate.AutoSize = true;
            this.lbltoDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltoDate.Location = new System.Drawing.Point(191, 23);
            this.lbltoDate.Name = "lbltoDate";
            this.lbltoDate.Size = new System.Drawing.Size(56, 15);
            this.lbltoDate.TabIndex = 6811;
            this.lbltoDate.Text = "To Date :";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(166, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 20);
            this.DTP1.TabIndex = 6812;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(337, 21);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 20);
            this.DTP2.TabIndex = 6813;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.CmbSup);
            this.groupBox1.Controls.Add(this.LblSub);
            this.groupBox1.Controls.Add(this.CmbSC);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.CmpYear);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.CmbTop);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.lbltoDate);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.BtnView);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(2, -1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1268, 60);
            this.groupBox1.TabIndex = 11;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // CmbSup
            // 
            this.CmbSup.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSup.FormattingEnabled = true;
            this.CmbSup.Items.AddRange(new object[] {
            "Based On Item",
            "Based On Supplier"});
            this.CmbSup.Location = new System.Drawing.Point(870, 21);
            this.CmbSup.Name = "CmbSup";
            this.CmbSup.Size = new System.Drawing.Size(146, 21);
            this.CmbSup.TabIndex = 6820;
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSub.Location = new System.Drawing.Point(800, 23);
            this.LblSub.Name = "LblSub";
            this.LblSub.Size = new System.Drawing.Size(64, 15);
            this.LblSub.TabIndex = 6819;
            this.LblSub.Text = "Sub Type :";
            // 
            // CmbSC
            // 
            this.CmbSC.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSC.FormattingEnabled = true;
            this.CmbSC.Items.AddRange(new object[] {
            "Based On Item",
            "Based On Subcontractor"});
            this.CmbSC.Location = new System.Drawing.Point(870, 22);
            this.CmbSC.Name = "CmbSC";
            this.CmbSC.Size = new System.Drawing.Size(146, 21);
            this.CmbSC.TabIndex = 6818;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(368, 23);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(79, 15);
            this.label3.TabIndex = 6817;
            this.label3.Text = "Report Type :";
            // 
            // CmpYear
            // 
            this.CmpYear.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmpYear.FormattingEnabled = true;
            this.CmpYear.Items.AddRange(new object[] {
            "Final Inspection",
            "InProcess Inspection",
            "Subcontractor Inspection"});
            this.CmpYear.Location = new System.Drawing.Point(452, 21);
            this.CmpYear.Name = "CmpYear";
            this.CmpYear.Size = new System.Drawing.Size(146, 21);
            this.CmpYear.TabIndex = 6816;
            this.CmpYear.SelectedIndexChanged += new System.EventHandler(this.CmpYear_SelectedIndexChanged_1);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(631, 23);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 15);
            this.label2.TabIndex = 6815;
            this.label2.Text = "Top Part :";
            // 
            // CmbTop
            // 
            this.CmbTop.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTop.FormattingEnabled = true;
            this.CmbTop.Items.AddRange(new object[] {
            "5",
            "10",
            "15",
            "20",
            "25",
            "30"});
            this.CmbTop.Location = new System.Drawing.Point(694, 20);
            this.CmbTop.Name = "CmbTop";
            this.CmbTop.Size = new System.Drawing.Size(63, 21);
            this.CmbTop.TabIndex = 6814;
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
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(1208, 24);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(41, 19);
            this.button2.TabIndex = 6792;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Visible = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(53, 63);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(72, 15);
            this.label5.TabIndex = 6819;
            this.label5.Text = "Sub Group :";
            this.label5.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(9, 62);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(78, 15);
            this.label4.TabIndex = 6818;
            this.label4.Text = "Main Group :";
            this.label4.Visible = false;
            // 
            // TxtSubGroupName
            // 
            this.TxtSubGroupName.BackColor = System.Drawing.Color.White;
            this.TxtSubGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupName.Location = new System.Drawing.Point(131, 60);
            this.TxtSubGroupName.Name = "TxtSubGroupName";
            this.TxtSubGroupName.ReadOnly = true;
            this.TxtSubGroupName.Size = new System.Drawing.Size(10, 21);
            this.TxtSubGroupName.TabIndex = 6817;
            this.TxtSubGroupName.Tag = "";
            this.TxtSubGroupName.Visible = false;
            this.TxtSubGroupName.DoubleClick += new System.EventHandler(this.TxtSubGroupName_DoubleClick);
            this.TxtSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGroupName_KeyDown);
            this.TxtSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubGroupName_KeyPress);
            // 
            // TxtMainGroupName
            // 
            this.TxtMainGroupName.BackColor = System.Drawing.Color.White;
            this.TxtMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGroupName.Location = new System.Drawing.Point(88, 60);
            this.TxtMainGroupName.Name = "TxtMainGroupName";
            this.TxtMainGroupName.ReadOnly = true;
            this.TxtMainGroupName.Size = new System.Drawing.Size(188, 21);
            this.TxtMainGroupName.TabIndex = 6816;
            this.TxtMainGroupName.Tag = "";
            this.TxtMainGroupName.Visible = false;
            this.TxtMainGroupName.DoubleClick += new System.EventHandler(this.TxtMainGroupName_DoubleClick);
            this.TxtMainGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainGroupName_KeyDown);
            this.TxtMainGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupName_KeyPress);
            // 
            // TxtMainGroupCode
            // 
            this.TxtMainGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGroupCode.Location = new System.Drawing.Point(188, 60);
            this.TxtMainGroupCode.Name = "TxtMainGroupCode";
            this.TxtMainGroupCode.ReadOnly = true;
            this.TxtMainGroupCode.Size = new System.Drawing.Size(36, 21);
            this.TxtMainGroupCode.TabIndex = 6820;
            this.TxtMainGroupCode.Tag = "";
            this.TxtMainGroupCode.Visible = false;
            // 
            // TxtSubGroupCode
            // 
            this.TxtSubGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtSubGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupCode.Location = new System.Drawing.Point(168, 61);
            this.TxtSubGroupCode.Name = "TxtSubGroupCode";
            this.TxtSubGroupCode.ReadOnly = true;
            this.TxtSubGroupCode.Size = new System.Drawing.Size(36, 21);
            this.TxtSubGroupCode.TabIndex = 6821;
            this.TxtSubGroupCode.Tag = "";
            this.TxtSubGroupCode.Visible = false;
            // 
            // FrmInspectionPPM
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1273, 591);
            this.Controls.Add(this.ChartDetails);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.TxtSubGroupName);
            this.Controls.Add(this.ItemDetails);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.TxtMainGroupName);
            this.Controls.Add(this.TxtMainGroupCode);
            this.Controls.Add(this.TxtSubGroupCode);
            this.Controls.Add(this.label5);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInspectionPPM";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Inspection PPM";
            this.Load += new System.EventHandler(this.RMPrice1_Load);
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ItemDetails.ResumeLayout(false);
            this.ItemDetails.PerformLayout();
            this.ChartDetails.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.DataVisualization.Charting.Chart chart1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        private System.Windows.Forms.GroupBox ItemDetails;
        private System.Windows.Forms.Button BtnClose;
        private System.Windows.Forms.GroupBox ChartDetails;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnView;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.Label lbltoDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbTop;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmpYear;
        private System.Windows.Forms.TextBox TxtSubGroupCode;
        private System.Windows.Forms.TextBox TxtMainGroupCode;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtSubGroupName;
        private System.Windows.Forms.TextBox TxtMainGroupName;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.ComboBox CmbSC;
        private System.Windows.Forms.ComboBox CmbSup;
    }
}