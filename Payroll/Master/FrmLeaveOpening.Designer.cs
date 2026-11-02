namespace SWOT_MFG
{
    partial class FrmLeaveOpening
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeaveOpening));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblLeaveType = new System.Windows.Forms.Label();
            this.CmbLeaveType = new System.Windows.Forms.ComboBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblLeaveDays = new System.Windows.Forms.Label();
            this.TxtLeaveDays = new System.Windows.Forms.TextBox();
            this.LblS4 = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.TxtEmployeeCode1 = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMonth = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSLeaveType = new System.Windows.Forms.Label();
            this.CmbSLeaveType = new System.Windows.Forms.ComboBox();
            this.GrdLeaveOpening = new SWOT_MFG.DataGridViewEx();
            this.EntryNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveDays = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Edit = new System.Windows.Forms.DataGridViewImageColumn();
            this.Delete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveOpening)).BeginInit();
            this.SuspendLayout();
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(253, 22);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 14;
            this.LblS1.Text = "*";
            // 
            // LblLeaveType
            // 
            this.LblLeaveType.AutoSize = true;
            this.LblLeaveType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLeaveType.Location = new System.Drawing.Point(35, 20);
            this.LblLeaveType.Name = "LblLeaveType";
            this.LblLeaveType.Size = new System.Drawing.Size(75, 15);
            this.LblLeaveType.TabIndex = 13;
            this.LblLeaveType.Text = "Leave Type :";
            // 
            // CmbLeaveType
            // 
            this.CmbLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbLeaveType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbLeaveType.FormattingEnabled = true;
            this.CmbLeaveType.Location = new System.Drawing.Point(116, 17);
            this.CmbLeaveType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbLeaveType.Name = "CmbLeaveType";
            this.CmbLeaveType.Size = new System.Drawing.Size(133, 23);
            this.CmbLeaveType.TabIndex = 12;
            this.CmbLeaveType.Tag = "S Leave Type";
            this.CmbLeaveType.Enter += new System.EventHandler(this.CmbLeaveType_Enter);
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(231, 48);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 53;
            this.LblS3.Text = "*";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(480, 46);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(105, 15);
            this.LblEmployeeName.TabIndex = 54;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.AcceptsReturn = true;
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(591, 42);
            this.TxtEmployeeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(175, 21);
            this.TxtEmployeeName.TabIndex = 51;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.Location = new System.Drawing.Point(12, 48);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblEmployeeCode.TabIndex = 52;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(116, 45);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(110, 21);
            this.TxtEmployeeCode.TabIndex = 50;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            this.TxtEmployeeCode.Validated += new System.EventHandler(this.TxtEmployeeCode_Validated);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(708, 20);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 55;
            this.LblS2.Text = "*";
            // 
            // LblLeaveDays
            // 
            this.LblLeaveDays.AutoSize = true;
            this.LblLeaveDays.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLeaveDays.Location = new System.Drawing.Point(509, 18);
            this.LblLeaveDays.Name = "LblLeaveDays";
            this.LblLeaveDays.Size = new System.Drawing.Size(76, 15);
            this.LblLeaveDays.TabIndex = 56;
            this.LblLeaveDays.Text = "Leave Days :";
            // 
            // TxtLeaveDays
            // 
            this.TxtLeaveDays.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLeaveDays.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLeaveDays.Location = new System.Drawing.Point(591, 16);
            this.TxtLeaveDays.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtLeaveDays.MaxLength = 4;
            this.TxtLeaveDays.Name = "TxtLeaveDays";
            this.TxtLeaveDays.Size = new System.Drawing.Size(110, 21);
            this.TxtLeaveDays.TabIndex = 57;
            this.TxtLeaveDays.Tag = "N Leave Days";
            this.TxtLeaveDays.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLeaveDays_KeyPress);
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(772, 46);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(12, 15);
            this.LblS4.TabIndex = 58;
            this.LblS4.Text = "*";
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(178, 17);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(48, 21);
            this.TxtAccountYear.TabIndex = 79;
            this.TxtAccountYear.Tag = "";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(116, 17);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryNo.MaxLength = 50;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(62, 21);
            this.TxtEntryNo.TabIndex = 78;
            this.TxtEntryNo.Tag = "";
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(591, 16);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryDate.MaxLength = 50;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.Size = new System.Drawing.Size(88, 21);
            this.TxtEntryDate.TabIndex = 80;
            this.TxtEntryDate.Tag = "";
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.TxtEmployeeCode1);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.LblMonth);
            this.GrpAdd.Controls.Add(this.CmbMonth);
            this.GrpAdd.Controls.Add(this.BtnProcess);
            this.GrpAdd.Controls.Add(this.LblHelp1);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.CmbLeaveType);
            this.GrpAdd.Controls.Add(this.LblLeaveType);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtEmployeeCode);
            this.GrpAdd.Controls.Add(this.LblEmployeeCode);
            this.GrpAdd.Controls.Add(this.TxtEmployeeName);
            this.GrpAdd.Controls.Add(this.LblEmployeeName);
            this.GrpAdd.Controls.Add(this.LblS3);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.TxtAccountYear);
            this.GrpAdd.Controls.Add(this.LblLeaveDays);
            this.GrpAdd.Controls.Add(this.TxtEntryNo);
            this.GrpAdd.Controls.Add(this.TxtLeaveDays);
            this.GrpAdd.Controls.Add(this.LblS4);
            this.GrpAdd.Controls.Add(this.TxtEntryDate);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(6, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(846, 119);
            this.GrpAdd.TabIndex = 87;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // TxtEmployeeCode1
            // 
            this.TxtEmployeeCode1.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode1.Location = new System.Drawing.Point(116, 71);
            this.TxtEmployeeCode1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeCode1.Name = "TxtEmployeeCode1";
            this.TxtEmployeeCode1.Size = new System.Drawing.Size(110, 21);
            this.TxtEmployeeCode1.TabIndex = 98;
            this.TxtEmployeeCode1.Tag = "S Employee Code";
            this.TxtEmployeeCode1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(7, 73);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(107, 15);
            this.label2.TabIndex = 97;
            this.label2.Text = "Employee Code1 :";
            this.label2.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(723, 72);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 96;
            this.label1.Text = "*";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(537, 71);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 95;
            this.LblMonth.Text = "Month :";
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
            this.CmbMonth.Location = new System.Drawing.Point(592, 68);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 94;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            this.CmbMonth.Validated += new System.EventHandler(this.CmbMonth_Validated);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(356, 22);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(117, 44);
            this.BtnProcess.TabIndex = 93;
            this.BtnProcess.Text = "&Leave Opening Transfer";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(250, 48);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 92;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(396, 77);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 91;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(295, 77);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 90;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblSLeaveType);
            this.GrpEdit.Controls.Add(this.CmbSLeaveType);
            this.GrpEdit.Controls.Add(this.GrdLeaveOpening);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(6, 121);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(846, 264);
            this.GrpEdit.TabIndex = 88;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(681, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 5;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSLeaveType
            // 
            this.LblSLeaveType.AutoSize = true;
            this.LblSLeaveType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSLeaveType.Location = new System.Drawing.Point(6, 23);
            this.LblSLeaveType.Name = "LblSLeaveType";
            this.LblSLeaveType.Size = new System.Drawing.Size(75, 15);
            this.LblSLeaveType.TabIndex = 7;
            this.LblSLeaveType.Text = "Leave Type :";
            // 
            // CmbSLeaveType
            // 
            this.CmbSLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSLeaveType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSLeaveType.FormattingEnabled = true;
            this.CmbSLeaveType.Location = new System.Drawing.Point(87, 20);
            this.CmbSLeaveType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbSLeaveType.Name = "CmbSLeaveType";
            this.CmbSLeaveType.Size = new System.Drawing.Size(134, 23);
            this.CmbSLeaveType.TabIndex = 4;
            this.CmbSLeaveType.Tag = "";
            this.CmbSLeaveType.SelectedIndexChanged += new System.EventHandler(this.CmbSLeaveType_SelectedIndexChanged);
            this.CmbSLeaveType.Enter += new System.EventHandler(this.CmbSLeaveType_Enter);
            // 
            // GrdLeaveOpening
            // 
            this.GrdLeaveOpening.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLeaveOpening.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLeaveOpening.ColumnHeadersHeight = 40;
            this.GrdLeaveOpening.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLeaveOpening.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EntryNo,
            this.LeaveType,
            this.LeaveDays,
            this.EmployeeCode,
            this.EmployeeName,
            this.Edit,
            this.Delete});
            this.GrdLeaveOpening.GridColor = System.Drawing.Color.Black;
            this.GrdLeaveOpening.Location = new System.Drawing.Point(11, 57);
            this.GrdLeaveOpening.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLeaveOpening.Name = "GrdLeaveOpening";
            this.GrdLeaveOpening.RowHeadersWidth = 70;
            this.GrdLeaveOpening.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLeaveOpening.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdLeaveOpening.Size = new System.Drawing.Size(817, 197);
            this.GrdLeaveOpening.TabIndex = 6;
            this.GrdLeaveOpening.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLeaveOpening_CellContentClick);
            this.GrdLeaveOpening.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLeaveOpening_RowsAdded);
            this.GrdLeaveOpening.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLeaveOpening_RowsRemoved);
            // 
            // EntryNo
            // 
            this.EntryNo.HeaderText = "Entry No";
            this.EntryNo.Name = "EntryNo";
            this.EntryNo.ReadOnly = true;
            this.EntryNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EntryNo.Visible = false;
            // 
            // LeaveType
            // 
            this.LeaveType.HeaderText = "Leave Type";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 125;
            // 
            // LeaveDays
            // 
            this.LeaveDays.HeaderText = "Leave Days";
            this.LeaveDays.Name = "LeaveDays";
            this.LeaveDays.ReadOnly = true;
            this.LeaveDays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Width = 150;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 200;
            // 
            // Edit
            // 
            this.Edit.HeaderText = "Edit";
            this.Edit.Image = ((System.Drawing.Image)(resources.GetObject("Edit.Image")));
            this.Edit.Name = "Edit";
            this.Edit.Width = 80;
            // 
            // Delete
            // 
            this.Delete.HeaderText = "Delete";
            this.Delete.Image = ((System.Drawing.Image)(resources.GetObject("Delete.Image")));
            this.Delete.Name = "Delete";
            this.Delete.Width = 80;
            // 
            // FrmLeaveOpening
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(864, 387);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLeaveOpening";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Leave Opening";
            this.Activated += new System.EventHandler(this.FrmLeaveOpening_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLeaveOpening_FormClosing);
            this.Load += new System.EventHandler(this.FrmLeaveOpening_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLeaveOpening_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveOpening)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblLeaveType;
        private System.Windows.Forms.ComboBox CmbLeaveType;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblLeaveDays;
        private System.Windows.Forms.TextBox TxtLeaveDays;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSLeaveType;
        private System.Windows.Forms.ComboBox CmbSLeaveType;
        private DataGridViewEx GrdLeaveOpening;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewTextBoxColumn EntryNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveDays;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewImageColumn Edit;
        private System.Windows.Forms.DataGridViewImageColumn Delete;
        private System.Windows.Forms.TextBox TxtEmployeeCode1;
        private System.Windows.Forms.Label label2;
    }
}