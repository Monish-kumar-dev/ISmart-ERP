namespace SWOT_MFG
{
    partial class AttendanceRegister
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(AttendanceRegister));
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
            this.chart1 = new System.Windows.Forms.DataVisualization.Charting.Chart();
            this.CmbDepartment = new System.Windows.Forms.ComboBox();
            this.LblType = new System.Windows.Forms.Label();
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
            this.cboEmpType = new System.Windows.Forms.ComboBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.lblemptype = new System.Windows.Forms.Label();
            this.Cmpemptype = new System.Windows.Forms.ComboBox();
            this.TxtInOut = new System.Windows.Forms.TextBox();
            this.TxtAbsent = new System.Windows.Forms.TextBox();
            this.TxtPresent = new System.Windows.Forms.TextBox();
            this.lblAbs = new System.Windows.Forms.Label();
            this.LblPre = new System.Windows.Forms.Label();
            this.TxtHalfPresent = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.ChkPunch = new System.Windows.Forms.CheckBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbEmpType = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtConName = new System.Windows.Forms.TextBox();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.TxtConCode = new System.Windows.Forms.TextBox();
            this.RbtnMonthWise = new System.Windows.Forms.RadioButton();
            this.RbtnDateWise = new System.Windows.Forms.RadioButton();
            this.label6 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.dateTimePicker3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.ChkLocAll = new System.Windows.Forms.CheckBox();
            this.ChkListLocation = new System.Windows.Forms.CheckedListBox();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.chart1)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Location = new System.Drawing.Point(800, 169);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(114, 21);
            this.TxtDate.TabIndex = 0;
            this.TxtDate.Visible = false;
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(854, 192);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 1;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Location = new System.Drawing.Point(833, 174);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 2;
            this.LblDate.Text = "Date :";
            this.LblDate.Visible = false;
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowFiltering = true;
            this.c1FlexGrid1.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.c1FlexGrid1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.c1FlexGrid1.BackColor = System.Drawing.Color.GhostWhite;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.c1FlexGrid1.ForeColor = System.Drawing.Color.MidnightBlue;
            this.c1FlexGrid1.Location = new System.Drawing.Point(5, 74);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Rows.Fixed = 2;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1306, 457);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.c1FlexGrid1.TabIndex = 3;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1134, 7);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 29);
            this.BtnProcess.TabIndex = 4;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1134, 42);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(81, 29);
            this.button1.TabIndex = 5;
            this.button1.Text = "Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1224, 7);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(81, 29);
            this._btnPrint.TabIndex = 432;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1225, 42);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(82, 29);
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
            this.CmbPrint.Location = new System.Drawing.Point(910, 182);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 23);
            this.CmbPrint.TabIndex = 430;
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
            this.chart1.Location = new System.Drawing.Point(852, 168);
            this.chart1.Name = "chart1";
            series1.ChartArea = "ChartArea1";
            series1.Legend = "Legend1";
            series1.Name = "Series1";
            this.chart1.Series.Add(series1);
            this.chart1.Size = new System.Drawing.Size(382, 319);
            this.chart1.TabIndex = 437;
            this.chart1.Text = "chart1";
            this.chart1.Visible = false;
            // 
            // CmbDepartment
            // 
            this.CmbDepartment.FormattingEnabled = true;
            this.CmbDepartment.Items.AddRange(new object[] {
            "All",
            "DepartmentWise"});
            this.CmbDepartment.Location = new System.Drawing.Point(752, 224);
            this.CmbDepartment.Name = "CmbDepartment";
            this.CmbDepartment.Size = new System.Drawing.Size(121, 23);
            this.CmbDepartment.TabIndex = 438;
            this.CmbDepartment.Visible = false;
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Location = new System.Drawing.Point(680, 219);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(39, 15);
            this.LblType.TabIndex = 439;
            this.LblType.Text = "Type :";
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(213, 74);
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.Size = new System.Drawing.Size(244, 21);
            this.TxtDeptName.TabIndex = 442;
            this.TxtDeptName.Visible = false;
            this.TxtDeptName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptName_KeyDown);
            this.TxtDeptName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptName_KeyPress);
            // 
            // LblDept
            // 
            this.LblDept.AutoSize = true;
            this.LblDept.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDept.Location = new System.Drawing.Point(32, 77);
            this.LblDept.Name = "LblDept";
            this.LblDept.Size = new System.Drawing.Size(78, 15);
            this.LblDept.TabIndex = 441;
            this.LblDept.Text = "Department :";
            this.LblDept.Visible = false;
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(113, 74);
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.Size = new System.Drawing.Size(100, 21);
            this.TxtDeptCode.TabIndex = 440;
            this.TxtDeptCode.Visible = false;
            this.TxtDeptCode.DoubleClick += new System.EventHandler(this.TxtDeptCode_DoubleClick);
            this.TxtDeptCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDeptCode_KeyDown);
            this.TxtDeptCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDeptCode_KeyPress);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(213, 74);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(244, 21);
            this.TxtEmployeeName.TabIndex = 445;
            this.TxtEmployeeName.Visible = false;
            this.TxtEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeName_KeyPress);
            // 
            // LblEmpl
            // 
            this.LblEmpl.AutoSize = true;
            this.LblEmpl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmpl.Location = new System.Drawing.Point(12, 71);
            this.LblEmpl.Name = "LblEmpl";
            this.LblEmpl.Size = new System.Drawing.Size(100, 15);
            this.LblEmpl.TabIndex = 444;
            this.LblEmpl.Text = "Employee Code :";
            this.LblEmpl.Visible = false;
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(113, 74);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(100, 21);
            this.TxtEmployeeCode.TabIndex = 443;
            this.TxtEmployeeCode.Visible = false;
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(452, 229);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(39, 15);
            this.label7.TabIndex = 447;
            this.label7.Text = "Type :";
            this.label7.Visible = false;
            // 
            // CmbFirstType
            // 
            this.CmbFirstType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFirstType.FormattingEnabled = true;
            this.CmbFirstType.Items.AddRange(new object[] {
            "Attendance Register"});
            this.CmbFirstType.Location = new System.Drawing.Point(499, 225);
            this.CmbFirstType.Name = "CmbFirstType";
            this.CmbFirstType.Size = new System.Drawing.Size(121, 23);
            this.CmbFirstType.TabIndex = 446;
            this.CmbFirstType.Visible = false;
            this.CmbFirstType.SelectedIndexChanged += new System.EventHandler(this.CmbFirstType_SelectedIndexChanged);
            // 
            // LblFrmDt
            // 
            this.LblFrmDt.AutoSize = true;
            this.LblFrmDt.Location = new System.Drawing.Point(833, 171);
            this.LblFrmDt.Name = "LblFrmDt";
            this.LblFrmDt.Size = new System.Drawing.Size(71, 15);
            this.LblFrmDt.TabIndex = 448;
            this.LblFrmDt.Text = "From Date :";
            this.LblFrmDt.Visible = false;
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(882, 213);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(56, 15);
            this.LblToDt.TabIndex = 449;
            this.LblToDt.Text = "To Date :";
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDt.Location = new System.Drawing.Point(771, 161);
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.Size = new System.Drawing.Size(115, 21);
            this.TxtFromDt.TabIndex = 450;
            this.TxtFromDt.Visible = false;
            this.TxtFromDt.TextChanged += new System.EventHandler(this.TxtFromDt_TextChanged);
            // 
            // TxtToDt
            // 
            this.TxtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDt.Location = new System.Drawing.Point(910, 219);
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.Size = new System.Drawing.Size(121, 21);
            this.TxtToDt.TabIndex = 451;
            this.TxtToDt.Visible = false;
            // 
            // ToDtp
            // 
            this.ToDtp.Location = new System.Drawing.Point(814, 181);
            this.ToDtp.Name = "ToDtp";
            this.ToDtp.Size = new System.Drawing.Size(19, 21);
            this.ToDtp.TabIndex = 452;
            this.ToDtp.ValueChanged += new System.EventHandler(this.ToDtp_ValueChanged);
            // 
            // FromDtp
            // 
            this.FromDtp.Location = new System.Drawing.Point(790, 222);
            this.FromDtp.Name = "FromDtp";
            this.FromDtp.Size = new System.Drawing.Size(20, 21);
            this.FromDtp.TabIndex = 453;
            this.FromDtp.ValueChanged += new System.EventHandler(this.FromDtp_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(637, 226);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(97, 15);
            this.label1.TabIndex = 455;
            this.label1.Text = "Employee Type :";
            this.label1.Visible = false;
            // 
            // cboEmpType
            // 
            this.cboEmpType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboEmpType.FormattingEnabled = true;
            this.cboEmpType.Items.AddRange(new object[] {
            "Employee",
            "Contract"});
            this.cboEmpType.Location = new System.Drawing.Point(736, 222);
            this.cboEmpType.Name = "cboEmpType";
            this.cboEmpType.Size = new System.Drawing.Size(121, 23);
            this.cboEmpType.TabIndex = 454;
            this.cboEmpType.Visible = false;
            this.cboEmpType.SelectedIndexChanged += new System.EventHandler(this.cboEmpType_SelectedIndexChanged);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(11, 19);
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
            this.TxtYear.Location = new System.Drawing.Point(201, 17);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(85, 21);
            this.TxtYear.TabIndex = 472;
            this.TxtYear.Tag = "N Year";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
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
            this.CmbMonth.Location = new System.Drawing.Point(62, 16);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(81, 23);
            this.CmbMonth.TabIndex = 471;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(160, 19);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 474;
            this.LblYear.Text = "Year :";
            this.LblYear.Visible = false;
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(289, 18);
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
            this.LblS3.Location = new System.Drawing.Point(146, 18);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 475;
            this.LblS3.Text = "*";
            // 
            // lblemptype
            // 
            this.lblemptype.AutoSize = true;
            this.lblemptype.Location = new System.Drawing.Point(637, 226);
            this.lblemptype.Name = "lblemptype";
            this.lblemptype.Size = new System.Drawing.Size(97, 15);
            this.lblemptype.TabIndex = 478;
            this.lblemptype.Text = "Employee Type :";
            this.lblemptype.Visible = false;
            // 
            // Cmpemptype
            // 
            this.Cmpemptype.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmpemptype.FormattingEnabled = true;
            this.Cmpemptype.Items.AddRange(new object[] {
            "Company",
            "Contract"});
            this.Cmpemptype.Location = new System.Drawing.Point(736, 222);
            this.Cmpemptype.Name = "Cmpemptype";
            this.Cmpemptype.Size = new System.Drawing.Size(121, 23);
            this.Cmpemptype.TabIndex = 477;
            this.Cmpemptype.Visible = false;
            // 
            // TxtInOut
            // 
            this.TxtInOut.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInOut.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInOut.Location = new System.Drawing.Point(684, 168);
            this.TxtInOut.Name = "TxtInOut";
            this.TxtInOut.Size = new System.Drawing.Size(119, 21);
            this.TxtInOut.TabIndex = 481;
            this.TxtInOut.Visible = false;
            // 
            // TxtAbsent
            // 
            this.TxtAbsent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAbsent.Location = new System.Drawing.Point(1141, 117);
            this.TxtAbsent.Name = "TxtAbsent";
            this.TxtAbsent.ReadOnly = true;
            this.TxtAbsent.Size = new System.Drawing.Size(100, 21);
            this.TxtAbsent.TabIndex = 433;
            this.TxtAbsent.Visible = false;
            // 
            // TxtPresent
            // 
            this.TxtPresent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPresent.Location = new System.Drawing.Point(947, 114);
            this.TxtPresent.Name = "TxtPresent";
            this.TxtPresent.ReadOnly = true;
            this.TxtPresent.Size = new System.Drawing.Size(100, 21);
            this.TxtPresent.TabIndex = 434;
            this.TxtPresent.Visible = false;
            // 
            // lblAbs
            // 
            this.lblAbs.AutoSize = true;
            this.lblAbs.Location = new System.Drawing.Point(1049, 119);
            this.lblAbs.Name = "lblAbs";
            this.lblAbs.Size = new System.Drawing.Size(84, 15);
            this.lblAbs.TabIndex = 435;
            this.lblAbs.Text = "No.Of Absent :";
            this.lblAbs.Visible = false;
            // 
            // LblPre
            // 
            this.LblPre.AutoSize = true;
            this.LblPre.Location = new System.Drawing.Point(857, 116);
            this.LblPre.Name = "LblPre";
            this.LblPre.Size = new System.Drawing.Size(89, 15);
            this.LblPre.TabIndex = 436;
            this.LblPre.Text = "No.Of Present :";
            this.LblPre.Visible = false;
            // 
            // TxtHalfPresent
            // 
            this.TxtHalfPresent.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHalfPresent.Location = new System.Drawing.Point(948, 141);
            this.TxtHalfPresent.Name = "TxtHalfPresent";
            this.TxtHalfPresent.ReadOnly = true;
            this.TxtHalfPresent.Size = new System.Drawing.Size(100, 21);
            this.TxtHalfPresent.TabIndex = 479;
            this.TxtHalfPresent.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(832, 143);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(114, 15);
            this.label2.TabIndex = 480;
            this.label2.Text = "No.Of Half Present :";
            this.label2.Visible = false;
            // 
            // ChkPunch
            // 
            this.ChkPunch.AutoSize = true;
            this.ChkPunch.Location = new System.Drawing.Point(1208, 163);
            this.ChkPunch.Name = "ChkPunch";
            this.ChkPunch.Size = new System.Drawing.Size(110, 19);
            this.ChkPunch.TabIndex = 482;
            this.ChkPunch.Text = "Punch Register";
            this.ChkPunch.UseVisualStyleBackColor = true;
            this.ChkPunch.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "PUNCH REGISTER",
            "ATTENDANCE REGISTER"});
            this.CmbType.Location = new System.Drawing.Point(357, 16);
            this.CmbType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(190, 23);
            this.CmbType.TabIndex = 483;
            this.CmbType.Tag = "S Type";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(312, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(39, 15);
            this.label3.TabIndex = 484;
            this.label3.Text = "Type :";
            // 
            // CmbEmpType
            // 
            this.CmbEmpType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbEmpType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbEmpType.FormattingEnabled = true;
            this.CmbEmpType.Items.AddRange(new object[] {
            "CONTRACT",
            "EMPLOYEE"});
            this.CmbEmpType.Location = new System.Drawing.Point(681, 16);
            this.CmbEmpType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbEmpType.Name = "CmbEmpType";
            this.CmbEmpType.Size = new System.Drawing.Size(135, 23);
            this.CmbEmpType.TabIndex = 485;
            this.CmbEmpType.Tag = "S Type";
            this.CmbEmpType.SelectedIndexChanged += new System.EventHandler(this.CmbEmpType_SelectedIndexChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(577, 18);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(97, 15);
            this.label4.TabIndex = 486;
            this.label4.Text = "Employee Type :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(633, 45);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(95, 15);
            this.label5.TabIndex = 487;
            this.label5.Text = "Contract Name :";
            this.label5.Click += new System.EventHandler(this.label5_Click);
            // 
            // TxtConName
            // 
            this.TxtConName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtConName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConName.Location = new System.Drawing.Point(730, 43);
            this.TxtConName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtConName.Name = "TxtConName";
            this.TxtConName.ReadOnly = true;
            this.TxtConName.Size = new System.Drawing.Size(196, 21);
            this.TxtConName.TabIndex = 488;
            this.TxtConName.TabStop = false;
            this.TxtConName.Tag = "S Contract Name";
            this.TxtConName.TextChanged += new System.EventHandler(this.TxtConName_TextChanged);
            this.TxtConName.DoubleClick += new System.EventHandler(this.TxtConName_DoubleClick);
            this.TxtConName.Enter += new System.EventHandler(this.TxtConName_Enter);
            this.TxtConName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtConName_KeyDown);
            this.TxtConName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtConName_KeyPress);
            this.TxtConName.Leave += new System.EventHandler(this.TxtConName_Leave);
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(873, 21);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(55, 15);
            this.LblHelp1.TabIndex = 490;
            this.LblHelp1.Text = "Press F1";
            this.LblHelp1.Visible = false;
            // 
            // TxtConCode
            // 
            this.TxtConCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtConCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConCode.Location = new System.Drawing.Point(742, 43);
            this.TxtConCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtConCode.Name = "TxtConCode";
            this.TxtConCode.ReadOnly = true;
            this.TxtConCode.Size = new System.Drawing.Size(149, 21);
            this.TxtConCode.TabIndex = 491;
            this.TxtConCode.TabStop = false;
            this.TxtConCode.Tag = "";
            // 
            // RbtnMonthWise
            // 
            this.RbtnMonthWise.AutoSize = true;
            this.RbtnMonthWise.Location = new System.Drawing.Point(27, 44);
            this.RbtnMonthWise.Name = "RbtnMonthWise";
            this.RbtnMonthWise.Size = new System.Drawing.Size(90, 19);
            this.RbtnMonthWise.TabIndex = 492;
            this.RbtnMonthWise.TabStop = true;
            this.RbtnMonthWise.Text = "Month Wise";
            this.RbtnMonthWise.UseVisualStyleBackColor = true;
            this.RbtnMonthWise.CheckedChanged += new System.EventHandler(this.RbtnMonthWise_CheckedChanged);
            // 
            // RbtnDateWise
            // 
            this.RbtnDateWise.AutoSize = true;
            this.RbtnDateWise.Location = new System.Drawing.Point(150, 45);
            this.RbtnDateWise.Name = "RbtnDateWise";
            this.RbtnDateWise.Size = new System.Drawing.Size(81, 19);
            this.RbtnDateWise.TabIndex = 493;
            this.RbtnDateWise.TabStop = true;
            this.RbtnDateWise.Text = "Date Wise";
            this.RbtnDateWise.UseVisualStyleBackColor = true;
            this.RbtnDateWise.CheckedChanged += new System.EventHandler(this.RbtnDateWise_CheckedChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(280, 46);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(71, 15);
            this.label6.TabIndex = 494;
            this.label6.Text = "From Date :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(464, 47);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(56, 15);
            this.label8.TabIndex = 495;
            this.label8.Text = "To Date :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(441, 46);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(15, 21);
            this.dateTimePicker2.TabIndex = 497;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(357, 46);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(97, 21);
            this.TxtFrom.TabIndex = 496;
            // 
            // dateTimePicker3
            // 
            this.dateTimePicker3.Location = new System.Drawing.Point(608, 45);
            this.dateTimePicker3.Name = "dateTimePicker3";
            this.dateTimePicker3.Size = new System.Drawing.Size(15, 21);
            this.dateTimePicker3.TabIndex = 499;
            this.dateTimePicker3.ValueChanged += new System.EventHandler(this.dateTimePicker3_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(526, 45);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(97, 21);
            this.TxtTo.TabIndex = 498;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label9.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label9.Location = new System.Drawing.Point(921, 8);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(63, 15);
            this.label9.TabIndex = 6669;
            this.label9.Text = "Location  :";
            // 
            // ChkLocAll
            // 
            this.ChkLocAll.AutoSize = true;
            this.ChkLocAll.Location = new System.Drawing.Point(941, 52);
            this.ChkLocAll.Name = "ChkLocAll";
            this.ChkLocAll.Size = new System.Drawing.Size(42, 19);
            this.ChkLocAll.TabIndex = 6667;
            this.ChkLocAll.Text = "All ";
            this.ChkLocAll.UseVisualStyleBackColor = true;
            this.ChkLocAll.CheckedChanged += new System.EventHandler(this.ChkLocAll_CheckedChanged);
            // 
            // ChkListLocation
            // 
            this.ChkListLocation.FormattingEnabled = true;
            this.ChkListLocation.Location = new System.Drawing.Point(985, 3);
            this.ChkListLocation.Name = "ChkListLocation";
            this.ChkListLocation.Size = new System.Drawing.Size(143, 68);
            this.ChkListLocation.TabIndex = 6668;
            this.ChkListLocation.SelectedIndexChanged += new System.EventHandler(this.ChkListLocation_SelectedIndexChanged);
            // 
            // AttendanceRegister
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1316, 535);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.ChkLocAll);
            this.Controls.Add(this.ChkListLocation);
            this.Controls.Add(this.dateTimePicker3);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.dateTimePicker2);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.RbtnDateWise);
            this.Controls.Add(this.RbtnMonthWise);
            this.Controls.Add(this.LblHelp1);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.CmbEmpType);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this._btnPrint);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.chart1);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.LblS4);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.lblemptype);
            this.Controls.Add(this.cboEmpType);
            this.Controls.Add(this.Cmpemptype);
            this.Controls.Add(this.TxtInOut);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtHalfPresent);
            this.Controls.Add(this.LblPre);
            this.Controls.Add(this.lblAbs);
            this.Controls.Add(this.TxtPresent);
            this.Controls.Add(this.TxtAbsent);
            this.Controls.Add(this.FromDtp);
            this.Controls.Add(this.ToDtp);
            this.Controls.Add(this.TxtToDt);
            this.Controls.Add(this.TxtFromDt);
            this.Controls.Add(this.LblToDt);
            this.Controls.Add(this.LblFrmDt);
            this.Controls.Add(this.CmbDepartment);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.LblDate);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.TxtDate);
            this.Controls.Add(this.CmbFirstType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.LblType);
            this.Controls.Add(this.LblEmpl);
            this.Controls.Add(this.TxtEmployeeCode);
            this.Controls.Add(this.TxtDeptName);
            this.Controls.Add(this.LblDept);
            this.Controls.Add(this.TxtDeptCode);
            this.Controls.Add(this.TxtEmployeeName);
            this.Controls.Add(this.ChkPunch);
            this.Controls.Add(this.TxtConName);
            this.Controls.Add(this.TxtConCode);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "AttendanceRegister";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Attendance Register";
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
        private System.Windows.Forms.DataVisualization.Charting.Chart chart1;
        private System.Windows.Forms.ComboBox CmbDepartment;
        private System.Windows.Forms.Label LblType;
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
        private System.Windows.Forms.ComboBox cboEmpType;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label lblemptype;
        private System.Windows.Forms.ComboBox Cmpemptype;
        private System.Windows.Forms.TextBox TxtInOut;
        private System.Windows.Forms.TextBox TxtAbsent;
        private System.Windows.Forms.TextBox TxtPresent;
        private System.Windows.Forms.Label lblAbs;
        private System.Windows.Forms.Label LblPre;
        private System.Windows.Forms.TextBox TxtHalfPresent;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.CheckBox ChkPunch;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbEmpType;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtConName;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.TextBox TxtConCode;
        private System.Windows.Forms.RadioButton RbtnMonthWise;
        private System.Windows.Forms.RadioButton RbtnDateWise;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.DateTimePicker dateTimePicker3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.CheckBox ChkLocAll;
        private System.Windows.Forms.CheckedListBox ChkListLocation;
    }
}