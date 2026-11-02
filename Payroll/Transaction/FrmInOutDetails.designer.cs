namespace SWOT_MFG
{
    partial class FrmInOutDetails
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInOutDetails));
            this.TxtWorkedHrs = new System.Windows.Forms.TextBox();
            this.LblWorkedHrs = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtEmployeeCode1 = new System.Windows.Forms.TextBox();
            this.dpkAttendanceDate = new System.Windows.Forms.DateTimePicker();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.GrdInOut = new SWOT_MFG.DataGridViewEx();
            this.AttendanceTime = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.InOrOut = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Delete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpBox3 = new System.Windows.Forms.GroupBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtPunchDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnAdd = new System.Windows.Forms.Button();
            this.LblS5 = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.CmbInOut = new System.Windows.Forms.ComboBox();
            this.LblInOut = new System.Windows.Forms.Label();
            this.TxtTime = new System.Windows.Forms.TextBox();
            this.LblTime = new System.Windows.Forms.Label();
            this.GrpBox1.SuspendLayout();
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInOut)).BeginInit();
            this.GrpBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // TxtWorkedHrs
            // 
            this.TxtWorkedHrs.BackColor = System.Drawing.Color.White;
            this.TxtWorkedHrs.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkedHrs.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWorkedHrs.Location = new System.Drawing.Point(563, 60);
            this.TxtWorkedHrs.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtWorkedHrs.Name = "TxtWorkedHrs";
            this.TxtWorkedHrs.ReadOnly = true;
            this.TxtWorkedHrs.Size = new System.Drawing.Size(125, 26);
            this.TxtWorkedHrs.TabIndex = 4;
            this.TxtWorkedHrs.Visible = false;
            // 
            // LblWorkedHrs
            // 
            this.LblWorkedHrs.AutoSize = true;
            this.LblWorkedHrs.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblWorkedHrs.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblWorkedHrs.Location = new System.Drawing.Point(470, 64);
            this.LblWorkedHrs.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblWorkedHrs.Name = "LblWorkedHrs";
            this.LblWorkedHrs.Size = new System.Drawing.Size(90, 18);
            this.LblWorkedHrs.TabIndex = 12;
            this.LblWorkedHrs.Text = "Worked Hrs. :";
            this.LblWorkedHrs.Visible = false;
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDate.Location = new System.Drawing.Point(83, 64);
            this.LblDate.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(44, 18);
            this.LblDate.TabIndex = 10;
            this.LblDate.Text = "Date :";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(15, 32);
            this.LblEmployeeCode.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(112, 18);
            this.LblEmployeeCode.TabIndex = 13;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeName.Location = new System.Drawing.Point(443, 32);
            this.LblEmployeeName.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblEmployeeName.TabIndex = 14;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.Color.White;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(130, 28);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 0;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.TextChanged += new System.EventHandler(this.TxtEmployeeCode_TextChanged);
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.Color.White;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(563, 28);
            this.TxtEmployeeName.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 1;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.label5);
            this.GrpBox1.Controls.Add(this.TxtEmployeeCode1);
            this.GrpBox1.Controls.Add(this.dpkAttendanceDate);
            this.GrpBox1.Controls.Add(this.TxtDate);
            this.GrpBox1.Controls.Add(this.LblHelp);
            this.GrpBox1.Controls.Add(this.LblS3);
            this.GrpBox1.Controls.Add(this.LblS2);
            this.GrpBox1.Controls.Add(this.LblS1);
            this.GrpBox1.Controls.Add(this.TxtEmployeeCode);
            this.GrpBox1.Controls.Add(this.LblDate);
            this.GrpBox1.Controls.Add(this.TxtEmployeeName);
            this.GrpBox1.Controls.Add(this.LblWorkedHrs);
            this.GrpBox1.Controls.Add(this.TxtWorkedHrs);
            this.GrpBox1.Controls.Add(this.LblEmployeeName);
            this.GrpBox1.Controls.Add(this.LblEmployeeCode);
            this.GrpBox1.Location = new System.Drawing.Point(4, -1);
            this.GrpBox1.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox1.Size = new System.Drawing.Size(821, 97);
            this.GrpBox1.TabIndex = 0;
            this.GrpBox1.TabStop = false;
            this.GrpBox1.Text = "Employee Details";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(261, 60);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(52, 15);
            this.label5.TabIndex = 441;
            this.label5.Text = "Emp Id :";
            this.label5.Visible = false;
            // 
            // TxtEmployeeCode1
            // 
            this.TxtEmployeeCode1.BackColor = System.Drawing.Color.White;
            this.TxtEmployeeCode1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode1.Location = new System.Drawing.Point(318, 60);
            this.TxtEmployeeCode1.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtEmployeeCode1.Name = "TxtEmployeeCode1";
            this.TxtEmployeeCode1.ReadOnly = true;
            this.TxtEmployeeCode1.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode1.TabIndex = 440;
            this.TxtEmployeeCode1.Tag = "S Employee Code";
            this.TxtEmployeeCode1.Visible = false;
            // 
            // dpkAttendanceDate
            // 
            this.dpkAttendanceDate.CustomFormat = "dd/MMM/yyyy";
            this.dpkAttendanceDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dpkAttendanceDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dpkAttendanceDate.Location = new System.Drawing.Point(199, 63);
            this.dpkAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dpkAttendanceDate.Name = "dpkAttendanceDate";
            this.dpkAttendanceDate.Size = new System.Drawing.Size(20, 21);
            this.dpkAttendanceDate.TabIndex = 438;
            this.dpkAttendanceDate.ValueChanged += new System.EventHandler(this.dpkAttendanceDate_ValueChanged);
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Location = new System.Drawing.Point(130, 63);
            this.TxtDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(88, 21);
            this.TxtDate.TabIndex = 439;
            this.TxtDate.Tag = "S Date";
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            this.TxtDate.Validated += new System.EventHandler(this.TxtDate_Validated);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(280, 30);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 58;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(238, 66);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 57;
            this.LblS3.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(771, 33);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 56;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(261, 33);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 55;
            this.LblS1.Text = "*";
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.GrdInOut);
            this.GrpBox2.Location = new System.Drawing.Point(5, 96);
            this.GrpBox2.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox2.Size = new System.Drawing.Size(819, 305);
            this.GrpBox2.TabIndex = 1;
            this.GrpBox2.TabStop = false;
            this.GrpBox2.Text = "In Out Details";
            // 
            // GrdInOut
            // 
            this.GrdInOut.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdInOut.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdInOut.ColumnHeadersHeight = 40;
            this.GrdInOut.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdInOut.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.AttendanceTime,
            this.InOrOut,
            this.Delete});
            this.GrdInOut.GridColor = System.Drawing.Color.Black;
            this.GrdInOut.Location = new System.Drawing.Point(115, 21);
            this.GrdInOut.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrdInOut.Name = "GrdInOut";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdInOut.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdInOut.RowHeadersWidth = 70;
            this.GrdInOut.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdInOut.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdInOut.Size = new System.Drawing.Size(589, 276);
            this.GrdInOut.TabIndex = 0;
            this.GrdInOut.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdInOut_CellContentClick);
            this.GrdInOut.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdInOut_RowsAdded);
            this.GrdInOut.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdInOut_RowsRemoved);
            // 
            // AttendanceTime
            // 
            this.AttendanceTime.HeaderText = "Attendance Time";
            this.AttendanceTime.Name = "AttendanceTime";
            this.AttendanceTime.ReadOnly = true;
            this.AttendanceTime.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AttendanceTime.Width = 300;
            // 
            // InOrOut
            // 
            this.InOrOut.HeaderText = "In / Out";
            this.InOrOut.Name = "InOrOut";
            this.InOrOut.ReadOnly = true;
            this.InOrOut.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.InOrOut.Visible = false;
            // 
            // Delete
            // 
            this.Delete.HeaderText = "Delete";
            this.Delete.Image = ((System.Drawing.Image)(resources.GetObject("Delete.Image")));
            this.Delete.Name = "Delete";
            // 
            // GrpBox3
            // 
            this.GrpBox3.Controls.Add(this.dateTimePicker1);
            this.GrpBox3.Controls.Add(this.TxtPunchDate);
            this.GrpBox3.Controls.Add(this.label1);
            this.GrpBox3.Controls.Add(this.LblMandatory);
            this.GrpBox3.Controls.Add(this.BtnCancel);
            this.GrpBox3.Controls.Add(this.BtnAdd);
            this.GrpBox3.Controls.Add(this.LblS5);
            this.GrpBox3.Controls.Add(this.LblS4);
            this.GrpBox3.Controls.Add(this.CmbInOut);
            this.GrpBox3.Controls.Add(this.LblInOut);
            this.GrpBox3.Controls.Add(this.TxtTime);
            this.GrpBox3.Controls.Add(this.LblTime);
            this.GrpBox3.Location = new System.Drawing.Point(5, 404);
            this.GrpBox3.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox3.Name = "GrpBox3";
            this.GrpBox3.Padding = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.GrpBox3.Size = new System.Drawing.Size(819, 102);
            this.GrpBox3.TabIndex = 2;
            this.GrpBox3.TabStop = false;
            this.GrpBox3.Text = "Add";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.CustomFormat = "dd/MMM/yyyy";
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dateTimePicker1.Location = new System.Drawing.Point(200, 33);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 440;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtPunchDate
            // 
            this.TxtPunchDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPunchDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPunchDate.Location = new System.Drawing.Point(131, 33);
            this.TxtPunchDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtPunchDate.Name = "TxtPunchDate";
            this.TxtPunchDate.ReadOnly = true;
            this.TxtPunchDate.Size = new System.Drawing.Size(88, 21);
            this.TxtPunchDate.TabIndex = 441;
            this.TxtPunchDate.Tag = "S Punch Date";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(42, 32);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(85, 18);
            this.label1.TabIndex = 78;
            this.label1.Text = "Punch Date :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(682, 82);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(133, 19);
            this.LblMandatory.TabIndex = 75;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(565, 62);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 74;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnAdd
            // 
            this.BtnAdd.BackColor = System.Drawing.Color.White;
            this.BtnAdd.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAdd.BackgroundImage")));
            this.BtnAdd.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAdd.ForeColor = System.Drawing.Color.White;
            this.BtnAdd.Location = new System.Drawing.Point(465, 62);
            this.BtnAdd.Name = "BtnAdd";
            this.BtnAdd.Size = new System.Drawing.Size(100, 34);
            this.BtnAdd.TabIndex = 2;
            this.BtnAdd.Text = "&Add";
            this.BtnAdd.UseVisualStyleBackColor = false;
            this.BtnAdd.Click += new System.EventHandler(this.BtnAdd_Click);
            // 
            // LblS5
            // 
            this.LblS5.AutoSize = true;
            this.LblS5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Location = new System.Drawing.Point(443, 72);
            this.LblS5.Name = "LblS5";
            this.LblS5.Size = new System.Drawing.Size(15, 18);
            this.LblS5.TabIndex = 73;
            this.LblS5.Text = "*";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(239, 70);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 72;
            this.LblS4.Text = "*";
            // 
            // CmbInOut
            // 
            this.CmbInOut.BackColor = System.Drawing.SystemColors.Window;
            this.CmbInOut.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbInOut.Font = new System.Drawing.Font("Calibri", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbInOut.FormattingEnabled = true;
            this.CmbInOut.Items.AddRange(new object[] {
            "In",
            "Out"});
            this.CmbInOut.Location = new System.Drawing.Point(348, 65);
            this.CmbInOut.Name = "CmbInOut";
            this.CmbInOut.Size = new System.Drawing.Size(87, 27);
            this.CmbInOut.TabIndex = 1;
            this.CmbInOut.Tag = "S In / Out ";
            // 
            // LblInOut
            // 
            this.LblInOut.AutoSize = true;
            this.LblInOut.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInOut.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblInOut.Location = new System.Drawing.Point(283, 69);
            this.LblInOut.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblInOut.Name = "LblInOut";
            this.LblInOut.Size = new System.Drawing.Size(62, 18);
            this.LblInOut.TabIndex = 16;
            this.LblInOut.Text = "In / Out :";
            // 
            // TxtTime
            // 
            this.TxtTime.BackColor = System.Drawing.Color.White;
            this.TxtTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTime.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTime.Location = new System.Drawing.Point(131, 65);
            this.TxtTime.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.TxtTime.MaxLength = 5;
            this.TxtTime.Name = "TxtTime";
            this.TxtTime.Size = new System.Drawing.Size(100, 26);
            this.TxtTime.TabIndex = 0;
            this.TxtTime.Tag = "S Time";
            this.TxtTime.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTime_KeyPress);
            // 
            // LblTime
            // 
            this.LblTime.AutoSize = true;
            this.LblTime.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTime.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTime.Location = new System.Drawing.Point(22, 68);
            this.LblTime.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblTime.Name = "LblTime";
            this.LblTime.Size = new System.Drawing.Size(105, 18);
            this.LblTime.TabIndex = 14;
            this.LblTime.Text = "Time (HH:MM) :";
            // 
            // FrmInOutDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 19F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(827, 508);
            this.Controls.Add(this.GrpBox3);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.GrpBox1);
            this.Font = new System.Drawing.Font("Calibri", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(3, 4, 3, 4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInOutDetails";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "In Out Details";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmInOutDetails_FormClosing);
            this.Load += new System.EventHandler(this.FrmInOutDetails_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmInOutDetails_KeyPress);
            this.GrpBox1.ResumeLayout(false);
            this.GrpBox1.PerformLayout();
            this.GrpBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInOut)).EndInit();
            this.GrpBox3.ResumeLayout(false);
            this.GrpBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TextBox TxtWorkedHrs;
        private System.Windows.Forms.Label LblWorkedHrs;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private DataGridViewEx GrdInOut;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.GroupBox GrpBox3;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblTime;
        private System.Windows.Forms.TextBox TxtTime;
        private System.Windows.Forms.Label LblInOut;
        private System.Windows.Forms.ComboBox CmbInOut;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS5;
        private System.Windows.Forms.Button BtnAdd;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.DataGridViewTextBoxColumn AttendanceTime;
        private System.Windows.Forms.DataGridViewTextBoxColumn InOrOut;
        private System.Windows.Forms.DataGridViewImageColumn Delete;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker dpkAttendanceDate;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtPunchDate;
        private System.Windows.Forms.TextBox TxtEmployeeCode1;
        private System.Windows.Forms.Label label5;
    }
}