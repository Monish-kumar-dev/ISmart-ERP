namespace SWOT_MFG
{
    partial class FrmSalaryManualAmount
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSalaryManualAmount));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.LblS7 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbEmpType = new System.Windows.Forms.ComboBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblHelp3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSLocationName = new System.Windows.Forms.TextBox();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.GrdAmountEntry = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdAttendanceEntry = new SWOT_MFG.DataGridViewEx();
            this.Date = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AttendanceType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AprovedBy = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAmountEntry)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttendanceEntry)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(321, 48);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 88;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(1, 2);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(800, 496);
            this.tabControl1.TabIndex = 90;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.FlxGrdSalaryProcess);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.LblS7);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.CmbEmpType);
            this.Add.Controls.Add(this.LblMonth);
            this.Add.Controls.Add(this.TxtYear);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Controls.Add(this.LblYear);
            this.Add.Controls.Add(this.LblHelp3);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtSLocationName);
            this.Add.Controls.Add(this.TxtSLocationCode);
            this.Add.Controls.Add(this.GrdAmountEntry);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(792, 470);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdSalaryProcess.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveDown;
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(6, 87);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.Count = 2;
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(779, 338);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 107;
            this.FlxGrdSalaryProcess.Tag = "";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdSalaryProcess.KeyPressEdit += new C1.Win.C1FlexGrid.KeyPressEditEventHandler(this.FlxGrdSalaryProcess_KeyPressEdit);
            this.FlxGrdSalaryProcess.DoubleClick += new System.EventHandler(this.FlxGrdSalaryProcess_DoubleClick);
            this.FlxGrdSalaryProcess.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxGrdSalaryProcess_KeyDown);
            this.FlxGrdSalaryProcess.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxGrdSalaryProcess_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(630, 43);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 106;
            this.label5.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(656, 18);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 105;
            this.label4.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(323, 16);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 104;
            this.label3.Text = "*";
            // 
            // LblS7
            // 
            this.LblS7.AutoSize = true;
            this.LblS7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS7.ForeColor = System.Drawing.Color.Blue;
            this.LblS7.Location = new System.Drawing.Point(269, 42);
            this.LblS7.Name = "LblS7";
            this.LblS7.Size = new System.Drawing.Size(12, 15);
            this.LblS7.TabIndex = 103;
            this.LblS7.Text = "*";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(569, 444);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(125, 18);
            this.LblMandatory.TabIndex = 102;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(250, 430);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(101, 32);
            this.BtnSubmit.TabIndex = 100;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(350, 430);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(101, 32);
            this.BtnCancel.TabIndex = 101;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(18, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(97, 15);
            this.label2.TabIndex = 99;
            this.label2.Text = "Employee Type :";
            // 
            // CmbEmpType
            // 
            this.CmbEmpType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbEmpType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbEmpType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbEmpType.FormattingEnabled = true;
            this.CmbEmpType.Location = new System.Drawing.Point(116, 37);
            this.CmbEmpType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbEmpType.Name = "CmbEmpType";
            this.CmbEmpType.Size = new System.Drawing.Size(147, 23);
            this.CmbEmpType.TabIndex = 94;
            this.CmbEmpType.Tag = "S Employee Type";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(472, 16);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 97;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(525, 40);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 96;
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
            this.CmbMonth.Location = new System.Drawing.Point(525, 13);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 95;
            this.CmbMonth.Tag = "S Month";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(482, 42);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 98;
            this.LblYear.Text = "Year :";
            // 
            // LblHelp3
            // 
            this.LblHelp3.AutoSize = true;
            this.LblHelp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp3.Location = new System.Drawing.Point(334, 18);
            this.LblHelp3.Name = "LblHelp3";
            this.LblHelp3.Size = new System.Drawing.Size(90, 13);
            this.LblHelp3.TabIndex = 92;
            this.LblHelp3.Text = "Fress F1 For Help";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(30, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(85, 13);
            this.label1.TabIndex = 90;
            this.label1.Text = "Location Name :";
            // 
            // TxtSLocationName
            // 
            this.TxtSLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationName.Enabled = false;
            this.TxtSLocationName.Location = new System.Drawing.Point(190, 13);
            this.TxtSLocationName.Name = "TxtSLocationName";
            this.TxtSLocationName.Size = new System.Drawing.Size(127, 20);
            this.TxtSLocationName.TabIndex = 91;
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Location = new System.Drawing.Point(117, 13);
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.Size = new System.Drawing.Size(73, 20);
            this.TxtSLocationCode.TabIndex = 93;
            this.TxtSLocationCode.Tag = "S Location Code";
            this.TxtSLocationCode.DoubleClick += new System.EventHandler(this.TxtSLocationCode_DoubleClick);
            this.TxtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationCode_KeyDown);
            this.TxtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationCode_KeyPress);
            // 
            // GrdAmountEntry
            // 
            this.GrdAmountEntry.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAmountEntry.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdAmountEntry.ColumnHeadersHeight = 40;
            this.GrdAmountEntry.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAmountEntry.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode1,
            this.EmployeeName1,
            this.DesignationCode,
            this.DesignationName,
            this.Column1});
            this.GrdAmountEntry.GridColor = System.Drawing.Color.Black;
            this.GrdAmountEntry.Location = new System.Drawing.Point(7, 89);
            this.GrdAmountEntry.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAmountEntry.Name = "GrdAmountEntry";
            this.GrdAmountEntry.RowHeadersWidth = 70;
            this.GrdAmountEntry.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAmountEntry.Size = new System.Drawing.Size(122, 82);
            this.GrdAmountEntry.TabIndex = 89;
            this.GrdAmountEntry.Tag = "";
            this.GrdAmountEntry.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAmountEntry_CellDoubleClick);
            this.GrdAmountEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdAmountEntry_KeyDown);
            this.GrdAmountEntry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdAmountEntry_KeyPress);
            // 
            // EmployeeCode1
            // 
            this.EmployeeCode1.HeaderText = "Employee Code";
            this.EmployeeCode1.Name = "EmployeeCode1";
            this.EmployeeCode1.ReadOnly = true;
            this.EmployeeCode1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // EmployeeName1
            // 
            this.EmployeeName1.HeaderText = "Employee Name";
            this.EmployeeName1.Name = "EmployeeName1";
            this.EmployeeName1.ReadOnly = true;
            this.EmployeeName1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName1.Width = 200;
            // 
            // DesignationCode
            // 
            this.DesignationCode.HeaderText = "Element Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            // 
            // DesignationName
            // 
            this.DesignationName.HeaderText = "Element Name";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.Width = 200;
            // 
            // Column1
            // 
            this.Column1.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.Column1.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column1.HeaderText = "Amount";
            this.Column1.Name = "Column1";
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.GrdAttendanceEntry);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(792, 470);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // GrdAttendanceEntry
            // 
            this.GrdAttendanceEntry.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAttendanceEntry.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdAttendanceEntry.ColumnHeadersHeight = 40;
            this.GrdAttendanceEntry.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAttendanceEntry.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Date,
            this.AttendanceType,
            this.AprovedBy,
            this.Column2,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdAttendanceEntry.GridColor = System.Drawing.Color.Black;
            this.GrdAttendanceEntry.Location = new System.Drawing.Point(48, 44);
            this.GrdAttendanceEntry.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAttendanceEntry.Name = "GrdAttendanceEntry";
            this.GrdAttendanceEntry.RowHeadersWidth = 70;
            this.GrdAttendanceEntry.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAttendanceEntry.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdAttendanceEntry.Size = new System.Drawing.Size(659, 415);
            this.GrdAttendanceEntry.TabIndex = 9;
            this.GrdAttendanceEntry.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttendanceEntry_CellContentClick);
            // 
            // Date
            // 
            this.Date.HeaderText = "Location Code";
            this.Date.Name = "Date";
            this.Date.ReadOnly = true;
            this.Date.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Date.Width = 125;
            // 
            // AttendanceType
            // 
            this.AttendanceType.HeaderText = "Employee Type";
            this.AttendanceType.Name = "AttendanceType";
            this.AttendanceType.ReadOnly = true;
            this.AttendanceType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AttendanceType.Width = 150;
            // 
            // AprovedBy
            // 
            this.AprovedBy.HeaderText = "Month";
            this.AprovedBy.Name = "AprovedBy";
            this.AprovedBy.ReadOnly = true;
            this.AprovedBy.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Year";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 50;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(577, 5);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 35);
            this.BtnShowAll.TabIndex = 10;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmSalaryManualAmount
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(802, 497);
            this.Controls.Add(this.tabControl1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSalaryManualAmount";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Salary Manual Entry ";
            this.Load += new System.EventHandler(this.FrmSalaryManualAmount_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAmountEntry)).EndInit();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttendanceEntry)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private SWOT_MFG.DataGridViewEx GrdAmountEntry;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblHelp3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSLocationName;
        private System.Windows.Forms.TextBox TxtSLocationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbEmpType;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblS7;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode1;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private TNumEditDataGridViewColumn Column1;
        private DataGridViewEx GrdAttendanceEntry;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn Date;
        private System.Windows.Forms.DataGridViewTextBoxColumn AttendanceType;
        private System.Windows.Forms.DataGridViewTextBoxColumn AprovedBy;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalaryProcess;
    }
}