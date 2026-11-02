namespace SWOT_MFG
{
    partial class PunchReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PunchReport));
            System.Windows.Forms.DataVisualization.Charting.ChartArea chartArea1 = new System.Windows.Forms.DataVisualization.Charting.ChartArea();
            System.Windows.Forms.DataVisualization.Charting.Legend legend1 = new System.Windows.Forms.DataVisualization.Charting.Legend();
            System.Windows.Forms.DataVisualization.Charting.Series series1 = new System.Windows.Forms.DataVisualization.Charting.Series();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.LblDate = new System.Windows.Forms.Label();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.TxtAbsent = new System.Windows.Forms.TextBox();
            this.TxtPresent = new System.Windows.Forms.TextBox();
            this.lblAbs = new System.Windows.Forms.Label();
            this.LblPre = new System.Windows.Forms.Label();
            this.chart1 = new System.Windows.Forms.DataVisualization.Charting.Chart();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.LblDept = new System.Windows.Forms.Label();
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmpl = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.CmbFirstType = new System.Windows.Forms.ComboBox();
            this.LblFrmDt = new System.Windows.Forms.Label();
            this.LblToDt = new System.Windows.Forms.Label();
            this.TxtFromDt = new System.Windows.Forms.TextBox();
            this.TxtToDt = new System.Windows.Forms.TextBox();
            this.ToDtp = new System.Windows.Forms.DateTimePicker();
            this.FromDtp = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.lblemptype = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtHalfPresent = new System.Windows.Forms.TextBox();
            this.TxtContractName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtContractCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbEmpcat = new System.Windows.Forms.ComboBox();
            this.TxtEmpType = new System.Windows.Forms.TextBox();
            this.ChkOT = new System.Windows.Forms.CheckBox();
            this.LblFilterBy = new System.Windows.Forms.Label();
            this.CmbFilterBy = new System.Windows.Forms.ComboBox();
            this.LblDeptCode = new System.Windows.Forms.Label();
            this.TxtDepCode = new System.Windows.Forms.TextBox();
            this.TxtDepName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtCmbSheetSize = new System.Windows.Forms.ComboBox();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Location = new System.Drawing.Point(751, 87);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(100, 21);
            this.TxtDate.TabIndex = 0;
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(848, 87);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 1;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Location = new System.Drawing.Point(710, 92);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 2;
            this.LblDate.Text = "Date :";
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.c1FlexGrid1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.Location = new System.Drawing.Point(12, 117);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1223, 414);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.c1FlexGrid1.TabIndex = 3;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1034, 1);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 29);
            this.BtnProcess.TabIndex = 4;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1133, 1);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 29);
            this.button1.TabIndex = 5;
            this.button1.Text = "Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1133, 33);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(93, 29);
            this._btnPrint.TabIndex = 432;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1034, 33);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 29);
            this.BtnExport.TabIndex = 431;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(919, 36);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(108, 23);
            this.CmbPrint.TabIndex = 430;
            // 
            // TxtAbsent
            // 
            this.TxtAbsent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAbsent.Location = new System.Drawing.Point(1141, 67);
            this.TxtAbsent.Name = "TxtAbsent";
            this.TxtAbsent.ReadOnly = true;
            this.TxtAbsent.Size = new System.Drawing.Size(100, 21);
            this.TxtAbsent.TabIndex = 433;
            // 
            // TxtPresent
            // 
            this.TxtPresent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPresent.Location = new System.Drawing.Point(947, 68);
            this.TxtPresent.Name = "TxtPresent";
            this.TxtPresent.ReadOnly = true;
            this.TxtPresent.Size = new System.Drawing.Size(100, 21);
            this.TxtPresent.TabIndex = 434;
            // 
            // lblAbs
            // 
            this.lblAbs.AutoSize = true;
            this.lblAbs.Location = new System.Drawing.Point(1049, 69);
            this.lblAbs.Name = "lblAbs";
            this.lblAbs.Size = new System.Drawing.Size(84, 15);
            this.lblAbs.TabIndex = 435;
            this.lblAbs.Text = "No.Of Absent :";
            // 
            // LblPre
            // 
            this.LblPre.AutoSize = true;
            this.LblPre.Location = new System.Drawing.Point(857, 70);
            this.LblPre.Name = "LblPre";
            this.LblPre.Size = new System.Drawing.Size(89, 15);
            this.LblPre.TabIndex = 436;
            this.LblPre.Text = "No.Of Present :";
            // 
            // chart1
            // 
            this.chart1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.chart1.BackImageTransparentColor = System.Drawing.Color.Blue;
            chartArea1.AxisX.Title = "Status";
            chartArea1.AxisY.Title = "Employees";
            chartArea1.Name = "ChartArea1";
            this.chart1.ChartAreas.Add(chartArea1);
            legend1.Name = "Legend1";
            this.chart1.Legends.Add(legend1);
            this.chart1.Location = new System.Drawing.Point(1219, 172);
            this.chart1.Name = "chart1";
            series1.ChartArea = "ChartArea1";
            series1.Legend = "Legend1";
            series1.Name = "Series1";
            this.chart1.Series.Add(series1);
            this.chart1.Size = new System.Drawing.Size(20, 319);
            this.chart1.TabIndex = 437;
            this.chart1.Text = "chart1";
            this.chart1.Visible = false;
            this.chart1.Click += new System.EventHandler(this.chart1_Click);
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(213, 85);
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.Size = new System.Drawing.Size(199, 21);
            this.TxtDeptName.TabIndex = 442;
            this.TxtDeptName.TextChanged += new System.EventHandler(this.TxtDeptName_TextChanged);
            this.TxtDeptName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptName_KeyDown);
            this.TxtDeptName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptName_KeyPress);
            // 
            // LblDept
            // 
            this.LblDept.AutoSize = true;
            this.LblDept.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDept.Location = new System.Drawing.Point(32, 88);
            this.LblDept.Name = "LblDept";
            this.LblDept.Size = new System.Drawing.Size(78, 15);
            this.LblDept.TabIndex = 441;
            this.LblDept.Text = "Department :";
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(113, 85);
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.Size = new System.Drawing.Size(100, 21);
            this.TxtDeptCode.TabIndex = 440;
            this.TxtDeptCode.DoubleClick += new System.EventHandler(this.TxtDeptCode_DoubleClick);
            this.TxtDeptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptCode_KeyDown);
            this.TxtDeptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptCode_KeyPress);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(213, 85);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(199, 21);
            this.TxtEmployeeName.TabIndex = 445;
            this.TxtEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeName_KeyPress);
            // 
            // LblEmpl
            // 
            this.LblEmpl.AutoSize = true;
            this.LblEmpl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmpl.Location = new System.Drawing.Point(11, 88);
            this.LblEmpl.Name = "LblEmpl";
            this.LblEmpl.Size = new System.Drawing.Size(100, 15);
            this.LblEmpl.TabIndex = 444;
            this.LblEmpl.Text = "Employee Code :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(113, 85);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(100, 21);
            this.TxtEmployeeCode.TabIndex = 443;
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(34, 11);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(39, 15);
            this.label7.TabIndex = 447;
            this.label7.Text = "Type :";
            // 
            // CmbFirstType
            // 
            this.CmbFirstType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFirstType.FormattingEnabled = true;
            this.CmbFirstType.Items.AddRange(new object[] {
            "DateWise",
            "EmployeeWise",
            "Attendance Register",
            "Late Coming",
            "Punch Missing",
            "Permission Details",
            "PresentEmpDetails",
            "Leave details",
            "Un-PunchDetails"});
            this.CmbFirstType.Location = new System.Drawing.Point(78, 7);
            this.CmbFirstType.Name = "CmbFirstType";
            this.CmbFirstType.Size = new System.Drawing.Size(121, 23);
            this.CmbFirstType.TabIndex = 446;
            this.CmbFirstType.SelectedIndexChanged += new System.EventHandler(this.CmbFirstType_SelectedIndexChanged);
            // 
            // LblFrmDt
            // 
            this.LblFrmDt.AutoSize = true;
            this.LblFrmDt.Location = new System.Drawing.Point(3, 63);
            this.LblFrmDt.Name = "LblFrmDt";
            this.LblFrmDt.Size = new System.Drawing.Size(71, 15);
            this.LblFrmDt.TabIndex = 448;
            this.LblFrmDt.Text = "From Date :";
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(245, 61);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(56, 15);
            this.LblToDt.TabIndex = 449;
            this.LblToDt.Text = "To Date :";
            this.LblToDt.Visible = false;
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDt.Location = new System.Drawing.Point(80, 61);
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.Size = new System.Drawing.Size(115, 21);
            this.TxtFromDt.TabIndex = 450;
            this.TxtFromDt.TextChanged += new System.EventHandler(this.TxtFromDt_TextChanged);
            // 
            // TxtToDt
            // 
            this.TxtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDt.Location = new System.Drawing.Point(306, 58);
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.Size = new System.Drawing.Size(121, 21);
            this.TxtToDt.TabIndex = 451;
            this.TxtToDt.Visible = false;
            // 
            // ToDtp
            // 
            this.ToDtp.Location = new System.Drawing.Point(410, 58);
            this.ToDtp.Name = "ToDtp";
            this.ToDtp.Size = new System.Drawing.Size(19, 21);
            this.ToDtp.TabIndex = 452;
            this.ToDtp.ValueChanged += new System.EventHandler(this.ToDtp_ValueChanged);
            // 
            // FromDtp
            // 
            this.FromDtp.Location = new System.Drawing.Point(177, 61);
            this.FromDtp.Name = "FromDtp";
            this.FromDtp.Size = new System.Drawing.Size(20, 21);
            this.FromDtp.TabIndex = 453;
            this.FromDtp.ValueChanged += new System.EventHandler(this.FromDtp_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(204, 9);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(97, 15);
            this.label1.TabIndex = 455;
            this.label1.Text = "Employee Type :";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(25, 37);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 473;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(307, 32);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 472;
            this.TxtYear.Tag = "N Year";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "Select",
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(79, 34);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(99, 23);
            this.CmbMonth.TabIndex = 471;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(263, 36);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 474;
            this.LblYear.Text = "Year :";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(378, 36);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 476;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(184, 36);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 475;
            this.LblS3.Text = "*";
            // 
            // lblemptype
            // 
            this.lblemptype.AutoSize = true;
            this.lblemptype.Location = new System.Drawing.Point(204, 9);
            this.lblemptype.Name = "lblemptype";
            this.lblemptype.Size = new System.Drawing.Size(97, 15);
            this.lblemptype.TabIndex = 478;
            this.lblemptype.Text = "Employee Type :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(635, 66);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(114, 15);
            this.label2.TabIndex = 480;
            this.label2.Text = "No.Of Half Present :";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // TxtHalfPresent
            // 
            this.TxtHalfPresent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHalfPresent.Location = new System.Drawing.Point(751, 64);
            this.TxtHalfPresent.Name = "TxtHalfPresent";
            this.TxtHalfPresent.ReadOnly = true;
            this.TxtHalfPresent.Size = new System.Drawing.Size(100, 21);
            this.TxtHalfPresent.TabIndex = 479;
            this.TxtHalfPresent.TextChanged += new System.EventHandler(this.TxtHalfPresent_TextChanged);
            // 
            // TxtContractName
            // 
            this.TxtContractName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContractName.Enabled = false;
            this.TxtContractName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtContractName.Location = new System.Drawing.Point(674, 6);
            this.TxtContractName.Name = "TxtContractName";
            this.TxtContractName.Size = new System.Drawing.Size(197, 21);
            this.TxtContractName.TabIndex = 488;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(482, 8);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(90, 15);
            this.label5.TabIndex = 487;
            this.label5.Text = "Contract Code :";
            // 
            // TxtContractCode
            // 
            this.TxtContractCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContractCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtContractCode.Location = new System.Drawing.Point(575, 6);
            this.TxtContractCode.Name = "TxtContractCode";
            this.TxtContractCode.Size = new System.Drawing.Size(100, 21);
            this.TxtContractCode.TabIndex = 486;
            this.TxtContractCode.DoubleClick += new System.EventHandler(this.TxtContractCode_DoubleClick);
            this.TxtContractCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtContractCode_KeyDown);
            this.TxtContractCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtContractCode_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(434, 34);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(119, 15);
            this.label3.TabIndex = 490;
            this.label3.Text = "Employee Category :";
            // 
            // CmbEmpcat
            // 
            this.CmbEmpcat.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbEmpcat.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbEmpcat.FormattingEnabled = true;
            this.CmbEmpcat.Items.AddRange(new object[] {
            "",
            "Employee",
            "Contract",
            "Staff",
            "Worker"});
            this.CmbEmpcat.Location = new System.Drawing.Point(557, 30);
            this.CmbEmpcat.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbEmpcat.Name = "CmbEmpcat";
            this.CmbEmpcat.Size = new System.Drawing.Size(140, 23);
            this.CmbEmpcat.TabIndex = 489;
            this.CmbEmpcat.Tag = "";
            this.CmbEmpcat.SelectedIndexChanged += new System.EventHandler(this.CmbEmpcat_SelectedIndexChanged);
            // 
            // TxtEmpType
            // 
            this.TxtEmpType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpType.Location = new System.Drawing.Point(306, 6);
            this.TxtEmpType.Name = "TxtEmpType";
            this.TxtEmpType.Size = new System.Drawing.Size(123, 21);
            this.TxtEmpType.TabIndex = 491;
            this.TxtEmpType.DoubleClick += new System.EventHandler(this.TxtEmpType_DoubleClick);
            this.TxtEmpType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpType_KeyDown);
            this.TxtEmpType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpType_KeyPress);
            // 
            // ChkOT
            // 
            this.ChkOT.AutoSize = true;
            this.ChkOT.Location = new System.Drawing.Point(488, 60);
            this.ChkOT.Name = "ChkOT";
            this.ChkOT.Size = new System.Drawing.Size(78, 19);
            this.ChkOT.TabIndex = 492;
            this.ChkOT.Text = "OT Hours";
            this.ChkOT.UseVisualStyleBackColor = true;
            // 
            // LblFilterBy
            // 
            this.LblFilterBy.AutoSize = true;
            this.LblFilterBy.Location = new System.Drawing.Point(719, 37);
            this.LblFilterBy.Name = "LblFilterBy";
            this.LblFilterBy.Size = new System.Drawing.Size(56, 15);
            this.LblFilterBy.TabIndex = 494;
            this.LblFilterBy.Text = "Filter By :";
            // 
            // CmbFilterBy
            // 
            this.CmbFilterBy.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFilterBy.FormattingEnabled = true;
            this.CmbFilterBy.Items.AddRange(new object[] {
            "All",
            "With ESI",
            "WithOut ESI"});
            this.CmbFilterBy.Location = new System.Drawing.Point(781, 33);
            this.CmbFilterBy.Name = "CmbFilterBy";
            this.CmbFilterBy.Size = new System.Drawing.Size(121, 23);
            this.CmbFilterBy.TabIndex = 493;
            // 
            // LblDeptCode
            // 
            this.LblDeptCode.AutoSize = true;
            this.LblDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeptCode.Location = new System.Drawing.Point(417, 89);
            this.LblDeptCode.Name = "LblDeptCode";
            this.LblDeptCode.Size = new System.Drawing.Size(110, 15);
            this.LblDeptCode.TabIndex = 495;
            this.LblDeptCode.Text = "Department Code :";
            this.LblDeptCode.Visible = false;
            // 
            // TxtDepCode
            // 
            this.TxtDepCode.Location = new System.Drawing.Point(527, 87);
            this.TxtDepCode.Name = "TxtDepCode";
            this.TxtDepCode.Size = new System.Drawing.Size(66, 21);
            this.TxtDepCode.TabIndex = 496;
            this.TxtDepCode.Visible = false;
            this.TxtDepCode.DoubleClick += new System.EventHandler(this.TxtDepCode_DoubleClick);
            this.TxtDepCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDepCode_KeyDown);
            this.TxtDepCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDepCode_KeyPress);
            // 
            // TxtDepName
            // 
            this.TxtDepName.Location = new System.Drawing.Point(592, 87);
            this.TxtDepName.Name = "TxtDepName";
            this.TxtDepName.Size = new System.Drawing.Size(117, 21);
            this.TxtDepName.TabIndex = 497;
            this.TxtDepName.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(876, 96);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(69, 15);
            this.label4.TabIndex = 498;
            this.label4.Text = "Page Size :";
            // 
            // TxtCmbSheetSize
            // 
            this.TxtCmbSheetSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.TxtCmbSheetSize.FormattingEnabled = true;
            this.TxtCmbSheetSize.Items.AddRange(new object[] {
            "A3",
            "A4"});
            this.TxtCmbSheetSize.Location = new System.Drawing.Point(947, 91);
            this.TxtCmbSheetSize.Name = "TxtCmbSheetSize";
            this.TxtCmbSheetSize.Size = new System.Drawing.Size(100, 23);
            this.TxtCmbSheetSize.TabIndex = 499;
            // 
            // PunchReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1247, 535);
            this.Controls.Add(this.TxtCmbSheetSize);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.TxtDepName);
            this.Controls.Add(this.TxtDepCode);
            this.Controls.Add(this.LblDeptCode);
            this.Controls.Add(this.LblFilterBy);
            this.Controls.Add(this.CmbFilterBy);
            this.Controls.Add(this.ChkOT);
            this.Controls.Add(this.TxtEmpType);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbEmpcat);
            this.Controls.Add(this.TxtContractName);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtContractCode);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtHalfPresent);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.FromDtp);
            this.Controls.Add(this.ToDtp);
            this.Controls.Add(this.TxtToDt);
            this.Controls.Add(this.TxtFromDt);
            this.Controls.Add(this.LblToDt);
            this.Controls.Add(this.LblFrmDt);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.CmbFirstType);
            this.Controls.Add(this.TxtEmployeeName);
            this.Controls.Add(this.LblEmpl);
            this.Controls.Add(this.TxtEmployeeCode);
            this.Controls.Add(this.TxtDeptName);
            this.Controls.Add(this.LblDept);
            this.Controls.Add(this.TxtDeptCode);
            this.Controls.Add(this.LblPre);
            this.Controls.Add(this.lblAbs);
            this.Controls.Add(this.TxtPresent);
            this.Controls.Add(this.TxtAbsent);
            this.Controls.Add(this._btnPrint);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.LblDate);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.TxtDate);
            this.Controls.Add(this.chart1);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.LblS4);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.lblemptype);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PunchReport";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Punch  Report";
            this.Activated += new System.EventHandler(this.PunchReport_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PunchReport_FormClosing);
            this.Load += new System.EventHandler(this.PunchReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label LblDate;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.TextBox TxtAbsent;
        private System.Windows.Forms.TextBox TxtPresent;
        private System.Windows.Forms.Label lblAbs;
        private System.Windows.Forms.Label LblPre;
        private System.Windows.Forms.DataVisualization.Charting.Chart chart1;
        private System.Windows.Forms.TextBox TxtDeptName;
        private System.Windows.Forms.Label LblDept;
        private System.Windows.Forms.TextBox TxtDeptCode;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmpl;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.ComboBox CmbFirstType;
        private System.Windows.Forms.Label LblFrmDt;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.TextBox TxtFromDt;
        private System.Windows.Forms.TextBox TxtToDt;
        private System.Windows.Forms.DateTimePicker ToDtp;
        private System.Windows.Forms.DateTimePicker FromDtp;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label lblemptype;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtHalfPresent;
        private System.Windows.Forms.TextBox TxtContractName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtContractCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbEmpcat;
        private System.Windows.Forms.TextBox TxtEmpType;
        private System.Windows.Forms.CheckBox ChkOT;
        private System.Windows.Forms.Label LblFilterBy;
        private System.Windows.Forms.ComboBox CmbFilterBy;
        private System.Windows.Forms.Label LblDeptCode;
        private System.Windows.Forms.TextBox TxtDepCode;
        private System.Windows.Forms.TextBox TxtDepName;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox TxtCmbSheetSize;
    }
}