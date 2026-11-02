namespace SWOT_MFG
{
    partial class FrmAttendanceEntryMain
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAttendanceEntryMain));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpAttandanceEntry = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.chkoutstationemployee = new System.Windows.Forms.CheckBox();
            this.BtnUpload = new System.Windows.Forms.Button();
            this.BtnDwnload = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblHelp3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblS8 = new System.Windows.Forms.Label();
            this.LblRemarks = new System.Windows.Forms.Label();
            this.LblApprovedBy = new System.Windows.Forms.Label();
            this.LblS7 = new System.Windows.Forms.Label();
            this.CmbAttendanceType = new System.Windows.Forms.ComboBox();
            this.LblAttendanceType = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS6 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.LblAttDate = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblProjectCode = new System.Windows.Forms.Label();
            this.LblProjectName = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtProjectCode = new System.Windows.Forms.TextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtProjectName = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.TxtApprovedby = new System.Windows.Forms.TextBox();
            this.TxtApprovedByCode = new System.Windows.Forms.TextBox();
            this.CmbNoonType = new System.Windows.Forms.ComboBox();
            this.TxtSLocationName = new System.Windows.Forms.TextBox();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlexAttenEntry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblSDate = new System.Windows.Forms.Label();
            this.SDTP = new System.Windows.Forms.DateTimePicker();
            this.TxtSDate = new System.Windows.Forms.TextBox();
            this.LblSAttDate = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSEmployeeName = new System.Windows.Forms.Label();
            this.TxtSEmployeeName = new System.Windows.Forms.TextBox();
            this.LblSEmployeeCode = new System.Windows.Forms.Label();
            this.TxtSEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.GrdAttEntry = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new SWOT_MFG.CalendarColumn();
            this.InTime = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.Column5 = new SWOT_MFG.CalendarColumn();
            this.OutTime = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.MachineId = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdAttendanceEntry = new SWOT_MFG.DataGridViewEx();
            this.Date = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AttendanceType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AprovedBy = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpAttandanceEntry.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexAttenEntry)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttEntry)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttendanceEntry)).BeginInit();
            this.SuspendLayout();
            // 
            // TpAttandanceEntry
            // 
            this.TpAttandanceEntry.Controls.Add(this.Add);
            this.TpAttandanceEntry.Controls.Add(this.Edit);
            this.TpAttandanceEntry.Location = new System.Drawing.Point(3, 0);
            this.TpAttandanceEntry.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpAttandanceEntry.Name = "TpAttandanceEntry";
            this.TpAttandanceEntry.SelectedIndex = 0;
            this.TpAttandanceEntry.Size = new System.Drawing.Size(976, 534);
            this.TpAttandanceEntry.TabIndex = 0;
            this.TpAttandanceEntry.SelectedIndexChanged += new System.EventHandler(this.TpAttandanceEntry_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.chkoutstationemployee);
            this.Add.Controls.Add(this.BtnUpload);
            this.Add.Controls.Add(this.BtnDwnload);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.GrdAttEntry);
            this.Add.Controls.Add(this.LblHelp3);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblInsertRow);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS8);
            this.Add.Controls.Add(this.LblRemarks);
            this.Add.Controls.Add(this.LblApprovedBy);
            this.Add.Controls.Add(this.LblS7);
            this.Add.Controls.Add(this.CmbAttendanceType);
            this.Add.Controls.Add(this.LblAttendanceType);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.LblS6);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtDate);
            this.Add.Controls.Add(this.LblAttDate);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblProjectCode);
            this.Add.Controls.Add(this.LblProjectName);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtProjectCode);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.TxtProjectName);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.TxtRemarks);
            this.Add.Controls.Add(this.TxtApprovedby);
            this.Add.Controls.Add(this.TxtApprovedByCode);
            this.Add.Controls.Add(this.CmbNoonType);
            this.Add.Controls.Add(this.TxtSLocationName);
            this.Add.Controls.Add(this.TxtSLocationCode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(968, 506);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // chkoutstationemployee
            // 
            this.chkoutstationemployee.AutoSize = true;
            this.chkoutstationemployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkoutstationemployee.Location = new System.Drawing.Point(294, 37);
            this.chkoutstationemployee.Name = "chkoutstationemployee";
            this.chkoutstationemployee.Size = new System.Drawing.Size(138, 19);
            this.chkoutstationemployee.TabIndex = 103;
            this.chkoutstationemployee.Text = "OutStationEmployee";
            this.chkoutstationemployee.UseVisualStyleBackColor = true;
            // 
            // BtnUpload
            // 
            this.BtnUpload.BackColor = System.Drawing.Color.White;
            this.BtnUpload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnUpload.BackgroundImage")));
            this.BtnUpload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnUpload.ForeColor = System.Drawing.Color.White;
            this.BtnUpload.Location = new System.Drawing.Point(783, 11);
            this.BtnUpload.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnUpload.Name = "BtnUpload";
            this.BtnUpload.Size = new System.Drawing.Size(77, 34);
            this.BtnUpload.TabIndex = 89;
            this.BtnUpload.Text = "&Upload";
            this.BtnUpload.UseVisualStyleBackColor = false;
            this.BtnUpload.Click += new System.EventHandler(this.BtnUpload_Click);
            // 
            // BtnDwnload
            // 
            this.BtnDwnload.BackColor = System.Drawing.Color.White;
            this.BtnDwnload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnDwnload.BackgroundImage")));
            this.BtnDwnload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnDwnload.ForeColor = System.Drawing.Color.White;
            this.BtnDwnload.Location = new System.Drawing.Point(697, 11);
            this.BtnDwnload.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnDwnload.Name = "BtnDwnload";
            this.BtnDwnload.Size = new System.Drawing.Size(77, 34);
            this.BtnDwnload.TabIndex = 88;
            this.BtnDwnload.Text = "&Download";
            this.BtnDwnload.UseVisualStyleBackColor = false;
            this.BtnDwnload.Click += new System.EventHandler(this.BtnDwnload_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(612, 11);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(76, 34);
            this.BtnProcess.TabIndex = 87;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblHelp3
            // 
            this.LblHelp3.AutoSize = true;
            this.LblHelp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp3.Location = new System.Drawing.Point(276, 11);
            this.LblHelp3.Name = "LblHelp3";
            this.LblHelp3.Size = new System.Drawing.Size(104, 15);
            this.LblHelp3.TabIndex = 85;
            this.LblHelp3.Text = "Fress F1 For Help";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(50, 10);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(97, 15);
            this.label1.TabIndex = 83;
            this.label1.Text = "Location Name :";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(32, 58);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 82;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(310, 58);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsertRow.TabIndex = 80;
            this.LblInsertRow.Text = "Press F3 To Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(557, 58);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(139, 15);
            this.LblDeleteRow.TabIndex = 81;
            this.LblDeleteRow.Text = "Press F2 To Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(604, 488);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 75;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(449, 434);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(346, 434);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblS8
            // 
            this.LblS8.AutoSize = true;
            this.LblS8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS8.ForeColor = System.Drawing.Color.Blue;
            this.LblS8.Location = new System.Drawing.Point(291, 350);
            this.LblS8.Name = "LblS8";
            this.LblS8.Size = new System.Drawing.Size(12, 15);
            this.LblS8.TabIndex = 72;
            this.LblS8.Text = "*";
            // 
            // LblRemarks
            // 
            this.LblRemarks.AutoSize = true;
            this.LblRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRemarks.Location = new System.Drawing.Point(47, 384);
            this.LblRemarks.Name = "LblRemarks";
            this.LblRemarks.Size = new System.Drawing.Size(63, 15);
            this.LblRemarks.TabIndex = 70;
            this.LblRemarks.Text = "Remarks :";
            // 
            // LblApprovedBy
            // 
            this.LblApprovedBy.AutoSize = true;
            this.LblApprovedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblApprovedBy.Location = new System.Drawing.Point(30, 350);
            this.LblApprovedBy.Name = "LblApprovedBy";
            this.LblApprovedBy.Size = new System.Drawing.Size(80, 15);
            this.LblApprovedBy.TabIndex = 67;
            this.LblApprovedBy.Text = "Approved By :";
            // 
            // LblS7
            // 
            this.LblS7.AutoSize = true;
            this.LblS7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS7.ForeColor = System.Drawing.Color.Blue;
            this.LblS7.Location = new System.Drawing.Point(268, 35);
            this.LblS7.Name = "LblS7";
            this.LblS7.Size = new System.Drawing.Size(12, 15);
            this.LblS7.TabIndex = 62;
            this.LblS7.Text = "*";
            // 
            // CmbAttendanceType
            // 
            this.CmbAttendanceType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbAttendanceType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAttendanceType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbAttendanceType.FormattingEnabled = true;
            this.CmbAttendanceType.Items.AddRange(new object[] {
            "OD",
            "OnSite"});
            this.CmbAttendanceType.Location = new System.Drawing.Point(151, 33);
            this.CmbAttendanceType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbAttendanceType.Name = "CmbAttendanceType";
            this.CmbAttendanceType.Size = new System.Drawing.Size(111, 23);
            this.CmbAttendanceType.TabIndex = 3;
            this.CmbAttendanceType.Tag = "S Attendance Type";
            // 
            // LblAttendanceType
            // 
            this.LblAttendanceType.AutoSize = true;
            this.LblAttendanceType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceType.Location = new System.Drawing.Point(44, 36);
            this.LblAttendanceType.Name = "LblAttendanceType";
            this.LblAttendanceType.Size = new System.Drawing.Size(103, 15);
            this.LblAttendanceType.TabIndex = 60;
            this.LblAttendanceType.Text = "Attendance Type :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(267, 128);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 58;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(553, 9);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(12, 15);
            this.LblS6.TabIndex = 57;
            this.LblS6.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(532, 8);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 5;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtDate
            // 
            this.TxtDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Location = new System.Drawing.Point(461, 8);
            this.TxtDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDate.MaxLength = 50;
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(88, 21);
            this.TxtDate.TabIndex = 4;
            this.TxtDate.Tag = "D Date";
            this.TxtDate.TextChanged += new System.EventHandler(this.TxtDate_TextChanged);
            this.TxtDate.Enter += new System.EventHandler(this.TxtDate_Enter);
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            this.TxtDate.Leave += new System.EventHandler(this.TxtDate_Leave);
            this.TxtDate.Validated += new System.EventHandler(this.TxtDate_Validated);
            // 
            // LblAttDate
            // 
            this.LblAttDate.AutoSize = true;
            this.LblAttDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttDate.Location = new System.Drawing.Point(419, 10);
            this.LblAttDate.Name = "LblAttDate";
            this.LblAttDate.Size = new System.Drawing.Size(39, 15);
            this.LblAttDate.TabIndex = 54;
            this.LblAttDate.Text = "Date :";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(667, 128);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 13;
            this.LblS2.Text = "*";
            this.LblS2.Visible = false;
            // 
            // LblProjectCode
            // 
            this.LblProjectCode.AutoSize = true;
            this.LblProjectCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProjectCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblProjectCode.Location = new System.Drawing.Point(49, 129);
            this.LblProjectCode.Name = "LblProjectCode";
            this.LblProjectCode.Size = new System.Drawing.Size(83, 15);
            this.LblProjectCode.TabIndex = 10;
            this.LblProjectCode.Text = "Project Code :";
            this.LblProjectCode.Visible = false;
            // 
            // LblProjectName
            // 
            this.LblProjectName.AutoSize = true;
            this.LblProjectName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProjectName.Location = new System.Drawing.Point(394, 129);
            this.LblProjectName.Name = "LblProjectName";
            this.LblProjectName.Size = new System.Drawing.Size(88, 15);
            this.LblProjectName.TabIndex = 12;
            this.LblProjectName.Text = "Project Name :";
            this.LblProjectName.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(253, 128);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 11;
            this.LblS1.Text = "*";
            this.LblS1.Visible = false;
            // 
            // TxtProjectCode
            // 
            this.TxtProjectCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProjectCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProjectCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProjectCode.Location = new System.Drawing.Point(136, 166);
            this.TxtProjectCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtProjectCode.MaxLength = 50;
            this.TxtProjectCode.Name = "TxtProjectCode";
            this.TxtProjectCode.Size = new System.Drawing.Size(111, 21);
            this.TxtProjectCode.TabIndex = 0;
            this.TxtProjectCode.Tag = "";
            this.TxtProjectCode.Visible = false;
            this.TxtProjectCode.DoubleClick += new System.EventHandler(this.TxtProjectCode_DoubleClick);
            this.TxtProjectCode.Enter += new System.EventHandler(this.TxtProjectCode_Enter);
            this.TxtProjectCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProjectCode_KeyDown);
            this.TxtProjectCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProjectCode_KeyPress);
            this.TxtProjectCode.Leave += new System.EventHandler(this.TxtProjectCode_Leave);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(193, 128);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(54, 21);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "";
            this.TxtAccountYear.Visible = false;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(139, 128);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryNo.MaxLength = 50;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(54, 21);
            this.TxtEntryNo.TabIndex = 0;
            this.TxtEntryNo.Tag = "";
            // 
            // TxtProjectName
            // 
            this.TxtProjectName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProjectName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProjectName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProjectName.Location = new System.Drawing.Point(461, 166);
            this.TxtProjectName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtProjectName.MaxLength = 100;
            this.TxtProjectName.Name = "TxtProjectName";
            this.TxtProjectName.ReadOnly = true;
            this.TxtProjectName.Size = new System.Drawing.Size(175, 21);
            this.TxtProjectName.TabIndex = 2;
            this.TxtProjectName.Tag = "";
            this.TxtProjectName.Visible = false;
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(488, 128);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryDate.MaxLength = 50;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.Size = new System.Drawing.Size(88, 21);
            this.TxtEntryDate.TabIndex = 78;
            this.TxtEntryDate.Tag = "";
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRemarks.Location = new System.Drawing.Point(112, 381);
            this.TxtRemarks.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtRemarks.MaxLength = 500;
            this.TxtRemarks.Multiline = true;
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(524, 39);
            this.TxtRemarks.TabIndex = 8;
            this.TxtRemarks.Tag = "";
            this.TxtRemarks.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRemarks_KeyDown);
            this.TxtRemarks.Leave += new System.EventHandler(this.TxtRemarks_Leave);
            // 
            // TxtApprovedby
            // 
            this.TxtApprovedby.AccessibleRole = System.Windows.Forms.AccessibleRole.None;
            this.TxtApprovedby.BackColor = System.Drawing.SystemColors.Window;
            this.TxtApprovedby.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedby.Enabled = false;
            this.TxtApprovedby.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedby.ImeMode = System.Windows.Forms.ImeMode.Off;
            this.TxtApprovedby.Location = new System.Drawing.Point(112, 347);
            this.TxtApprovedby.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtApprovedby.Name = "TxtApprovedby";
            this.TxtApprovedby.ReadOnly = true;
            this.TxtApprovedby.Size = new System.Drawing.Size(175, 21);
            this.TxtApprovedby.TabIndex = 7;
            this.TxtApprovedby.Tag = "S Approved By";
            this.TxtApprovedby.WordWrap = false;
            // 
            // TxtApprovedByCode
            // 
            this.TxtApprovedByCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtApprovedByCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApprovedByCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApprovedByCode.Location = new System.Drawing.Point(124, 347);
            this.TxtApprovedByCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtApprovedByCode.Name = "TxtApprovedByCode";
            this.TxtApprovedByCode.ReadOnly = true;
            this.TxtApprovedByCode.Size = new System.Drawing.Size(110, 21);
            this.TxtApprovedByCode.TabIndex = 69;
            this.TxtApprovedByCode.Tag = "";
            // 
            // CmbNoonType
            // 
            this.CmbNoonType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbNoonType.FormattingEnabled = true;
            this.CmbNoonType.Items.AddRange(new object[] {
            "",
            "FN",
            "AN"});
            this.CmbNoonType.Location = new System.Drawing.Point(287, 166);
            this.CmbNoonType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbNoonType.Name = "CmbNoonType";
            this.CmbNoonType.Size = new System.Drawing.Size(57, 23);
            this.CmbNoonType.TabIndex = 6;
            this.CmbNoonType.Tag = "";
            this.CmbNoonType.Visible = false;
            // 
            // TxtSLocationName
            // 
            this.TxtSLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationName.Location = new System.Drawing.Point(151, 8);
            this.TxtSLocationName.Name = "TxtSLocationName";
            this.TxtSLocationName.Size = new System.Drawing.Size(111, 21);
            this.TxtSLocationName.TabIndex = 84;
            this.TxtSLocationName.DoubleClick += new System.EventHandler(this.TxtSLocationName_DoubleClick);
            this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);
            this.TxtSLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationName_KeyDown);
            this.TxtSLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationName_KeyPress);
            this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
            this.TxtSLocationName.Validated += new System.EventHandler(this.TxtSLocationName_Validated);
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Location = new System.Drawing.Point(151, 8);
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.Size = new System.Drawing.Size(100, 21);
            this.TxtSLocationCode.TabIndex = 86;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.FlexAttenEntry);
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.SDTP);
            this.Edit.Controls.Add(this.TxtSDate);
            this.Edit.Controls.Add(this.LblSAttDate);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdAttendanceEntry);
            this.Edit.Controls.Add(this.LblSEmployeeName);
            this.Edit.Controls.Add(this.TxtSEmployeeName);
            this.Edit.Controls.Add(this.LblSEmployeeCode);
            this.Edit.Controls.Add(this.TxtSEmployeeCode);
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(968, 506);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlexAttenEntry
            // 
            this.FlexAttenEntry.AllowFiltering = true;
            this.FlexAttenEntry.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexAttenEntry.AutoGenerateColumns = false;
            this.FlexAttenEntry.ColumnInfo = resources.GetString("FlexAttenEntry.ColumnInfo");
            this.FlexAttenEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlexAttenEntry.Location = new System.Drawing.Point(156, 58);
            this.FlexAttenEntry.Name = "FlexAttenEntry";
            this.FlexAttenEntry.Rows.Count = 2;
            this.FlexAttenEntry.Rows.DefaultSize = 19;
            this.FlexAttenEntry.Size = new System.Drawing.Size(678, 356);
            this.FlexAttenEntry.StyleInfo = resources.GetString("FlexAttenEntry.StyleInfo");
            this.FlexAttenEntry.TabIndex = 441;
            this.FlexAttenEntry.TabStop = false;
            this.FlexAttenEntry.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexAttenEntry_MouseClick);
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(297, 17);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 60;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // SDTP
            // 
            this.SDTP.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.SDTP.Location = new System.Drawing.Point(274, 14);
            this.SDTP.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.SDTP.Name = "SDTP";
            this.SDTP.Size = new System.Drawing.Size(18, 21);
            this.SDTP.TabIndex = 59;
            this.SDTP.Visible = false;
            this.SDTP.ValueChanged += new System.EventHandler(this.SDTP_ValueChanged);
            this.SDTP.Validated += new System.EventHandler(this.SDTP_Validated);
            // 
            // TxtSDate
            // 
            this.TxtSDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSDate.Location = new System.Drawing.Point(204, 14);
            this.TxtSDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSDate.MaxLength = 50;
            this.TxtSDate.Name = "TxtSDate";
            this.TxtSDate.Size = new System.Drawing.Size(88, 21);
            this.TxtSDate.TabIndex = 58;
            this.TxtSDate.Tag = "";
            this.TxtSDate.Visible = false;
            this.TxtSDate.TextChanged += new System.EventHandler(this.TxtSDate_TextChanged);
            this.TxtSDate.Enter += new System.EventHandler(this.TxtSDate_Enter);
            this.TxtSDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDate_KeyPress);
            this.TxtSDate.Leave += new System.EventHandler(this.TxtSDate_Leave);
            this.TxtSDate.Validated += new System.EventHandler(this.TxtSDate_Validated);
            // 
            // LblSAttDate
            // 
            this.LblSAttDate.AutoSize = true;
            this.LblSAttDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSAttDate.Location = new System.Drawing.Point(162, 17);
            this.LblSAttDate.Name = "LblSAttDate";
            this.LblSAttDate.Size = new System.Drawing.Size(39, 15);
            this.LblSAttDate.TabIndex = 57;
            this.LblSAttDate.Text = "Date :";
            this.LblSAttDate.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(632, 6);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 8;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSEmployeeName
            // 
            this.LblSEmployeeName.AutoSize = true;
            this.LblSEmployeeName.Location = new System.Drawing.Point(489, 147);
            this.LblSEmployeeName.Name = "LblSEmployeeName";
            this.LblSEmployeeName.Size = new System.Drawing.Size(105, 15);
            this.LblSEmployeeName.TabIndex = 65;
            this.LblSEmployeeName.Text = "Employee Name :";
            this.LblSEmployeeName.Visible = false;
            // 
            // TxtSEmployeeName
            // 
            this.TxtSEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeName.Location = new System.Drawing.Point(362, 202);
            this.TxtSEmployeeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSEmployeeName.MaxLength = 100;
            this.TxtSEmployeeName.Name = "TxtSEmployeeName";
            this.TxtSEmployeeName.ReadOnly = true;
            this.TxtSEmployeeName.Size = new System.Drawing.Size(175, 21);
            this.TxtSEmployeeName.TabIndex = 62;
            this.TxtSEmployeeName.Tag = "";
            this.TxtSEmployeeName.Visible = false;
            // 
            // LblSEmployeeCode
            // 
            this.LblSEmployeeCode.AutoSize = true;
            this.LblSEmployeeCode.Location = new System.Drawing.Point(153, 147);
            this.LblSEmployeeCode.Name = "LblSEmployeeCode";
            this.LblSEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblSEmployeeCode.TabIndex = 63;
            this.LblSEmployeeCode.Text = "Employee Code :";
            this.LblSEmployeeCode.Visible = false;
            // 
            // TxtSEmployeeCode
            // 
            this.TxtSEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeCode.Location = new System.Drawing.Point(257, 144);
            this.TxtSEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSEmployeeCode.MaxLength = 50;
            this.TxtSEmployeeCode.Name = "TxtSEmployeeCode";
            this.TxtSEmployeeCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSEmployeeCode.TabIndex = 61;
            this.TxtSEmployeeCode.Tag = "";
            this.TxtSEmployeeCode.Visible = false;
            this.TxtSEmployeeCode.TextChanged += new System.EventHandler(this.TxtSEmployeeCode_TextChanged);
            this.TxtSEmployeeCode.DoubleClick += new System.EventHandler(this.TxtSEmployeeCode_DoubleClick);
            this.TxtSEmployeeCode.Enter += new System.EventHandler(this.TxtSEmployeeCode_Enter);
            this.TxtSEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEmployeeCode_KeyDown);
            this.TxtSEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEmployeeCode_KeyPress);
            this.TxtSEmployeeCode.Leave += new System.EventHandler(this.TxtSEmployeeCode_Leave);
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(372, 147);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(105, 15);
            this.LblSHelp.TabIndex = 64;
            this.LblSHelp.Text = "Press F1 For Help";
            this.LblSHelp.Visible = false;
            // 
            // GrdAttEntry
            // 
            this.GrdAttEntry.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAttEntry.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdAttEntry.ColumnHeadersHeight = 40;
            this.GrdAttEntry.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAttEntry.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode1,
            this.EmployeeName1,
            this.DesignationCode,
            this.DesignationName,
            this.Column3,
            this.InTime,
            this.Column5,
            this.OutTime,
            this.Column1,
            this.MachineId});
            this.GrdAttEntry.GridColor = System.Drawing.Color.Black;
            this.GrdAttEntry.Location = new System.Drawing.Point(6, 78);
            this.GrdAttEntry.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAttEntry.Name = "GrdAttEntry";
            this.GrdAttEntry.RowHeadersWidth = 70;
            this.GrdAttEntry.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAttEntry.Size = new System.Drawing.Size(957, 260);
            this.GrdAttEntry.TabIndex = 10;
            this.GrdAttEntry.Tag = "SSSSOOOOOO";
            this.GrdAttEntry.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttEntry_CellDoubleClick);
            this.GrdAttEntry.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttEntry_CellEndEdit);
            this.GrdAttEntry.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttEntry_CellEnter);
            this.GrdAttEntry.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttEntry_CellLeave);
            this.GrdAttEntry.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdAttEntry_RowsAdded);
            this.GrdAttEntry.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdAttEntry_RowsRemoved);
            this.GrdAttEntry.RowValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttEntry_RowValidated);
            this.GrdAttEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdAttEntry_KeyDown);
            this.GrdAttEntry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdAttEntry_KeyPress);
            this.GrdAttEntry.Validating += new System.ComponentModel.CancelEventHandler(this.GrdAttEntry_Validating);
            this.GrdAttEntry.Validated += new System.EventHandler(this.GrdAttEntry_Validated);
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
            this.DesignationCode.HeaderText = "Designation Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.Visible = false;
            // 
            // DesignationName
            // 
            this.DesignationName.HeaderText = "Designation Name";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.Width = 180;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "In Date";
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // InTime
            // 
            this.InTime.HeaderText = "In Time";
            this.InTime.Name = "InTime";
            this.InTime.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "Out Date";
            this.Column5.Name = "Column5";
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // OutTime
            // 
            this.OutTime.HeaderText = "Out Time";
            this.OutTime.Name = "OutTime";
            this.OutTime.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Noon Type";
            this.Column1.Items.AddRange(new object[] {
            "",
            "FN",
            "AF"});
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.False;
            // 
            // MachineId
            // 
            this.MachineId.HeaderText = "MachineId";
            this.MachineId.Name = "MachineId";
            // 
            // GrdAttendanceEntry
            // 
            this.GrdAttendanceEntry.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAttendanceEntry.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdAttendanceEntry.ColumnHeadersHeight = 40;
            this.GrdAttendanceEntry.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAttendanceEntry.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Date,
            this.AttendanceType,
            this.AprovedBy,
            this.Column2,
            this.Column4,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdAttendanceEntry.GridColor = System.Drawing.Color.Black;
            this.GrdAttendanceEntry.Location = new System.Drawing.Point(6, 431);
            this.GrdAttendanceEntry.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdAttendanceEntry.Name = "GrdAttendanceEntry";
            this.GrdAttendanceEntry.RowHeadersWidth = 70;
            this.GrdAttendanceEntry.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAttendanceEntry.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdAttendanceEntry.Size = new System.Drawing.Size(236, 70);
            this.GrdAttendanceEntry.TabIndex = 0;
            this.GrdAttendanceEntry.Visible = false;
            this.GrdAttendanceEntry.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAttendanceEntry_CellContentClick);
            this.GrdAttendanceEntry.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(this.GrdAttendanceEntry_CellFormatting);
            this.GrdAttendanceEntry.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdAttendanceEntry_RowsAdded);
            this.GrdAttendanceEntry.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdAttendanceEntry_RowsRemoved);
            // 
            // Date
            // 
            this.Date.HeaderText = "Date";
            this.Date.Name = "Date";
            this.Date.ReadOnly = true;
            this.Date.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Date.Width = 125;
            // 
            // AttendanceType
            // 
            this.AttendanceType.HeaderText = "Attendance Type";
            this.AttendanceType.Name = "AttendanceType";
            this.AttendanceType.ReadOnly = true;
            this.AttendanceType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AttendanceType.Width = 150;
            // 
            // AprovedBy
            // 
            this.AprovedBy.HeaderText = "Aproved By";
            this.AprovedBy.Name = "AprovedBy";
            this.AprovedBy.ReadOnly = true;
            this.AprovedBy.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AprovedBy.Width = 200;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Location Code";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Visible = false;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Location Name";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.Width = 120;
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
            // FrmAttendanceEntryMain
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(979, 536);
            this.Controls.Add(this.TpAttandanceEntry);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAttendanceEntryMain";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Attendance Entry";
            this.Activated += new System.EventHandler(this.FrmAttendanceEntry_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAttendanceEntry_FormClosing);
            this.Load += new System.EventHandler(this.FrmAttendanceEntry_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmAttendanceEntry_KeyPress);
            this.TpAttandanceEntry.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexAttenEntry)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttEntry)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAttendanceEntry)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpAttandanceEntry;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblAttDate;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Label LblAttendanceType;
        private System.Windows.Forms.ComboBox CmbAttendanceType;
        private System.Windows.Forms.Label LblS7;
        private System.Windows.Forms.Label LblApprovedBy;
        private System.Windows.Forms.TextBox TxtApprovedByCode;
        private System.Windows.Forms.Label LblRemarks;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label LblS8;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private DataGridViewEx GrdAttendanceEntry;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DateTimePicker SDTP;
        private System.Windows.Forms.TextBox TxtSDate;
        private System.Windows.Forms.Label LblSAttDate;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.Label LblSEmployeeName;
        private System.Windows.Forms.TextBox TxtSEmployeeName;
        private System.Windows.Forms.Label LblSEmployeeCode;
        private System.Windows.Forms.TextBox TxtSEmployeeCode;
        private System.Windows.Forms.Label LblSHelp;
        private DataGridViewEx GrdAttEntry;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.ComboBox CmbNoonType;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblProjectCode;
        private System.Windows.Forms.Label LblProjectName;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtProjectCode;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.TextBox TxtProjectName;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.TextBox TxtSLocationName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHelp3;
        private System.Windows.Forms.TextBox TxtSLocationCode;
        private System.Windows.Forms.TextBox TxtApprovedby;
        //   private MayaApp.bin.Debug.DataReport.CachedCashPaymentData cachedCashPaymentData1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DataGridViewTextBoxColumn Date;
        private System.Windows.Forms.DataGridViewTextBoxColumn AttendanceType;
        private System.Windows.Forms.DataGridViewTextBoxColumn AprovedBy;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexAttenEntry;
        private System.Windows.Forms.Button BtnUpload;
        private System.Windows.Forms.Button BtnDwnload;
        private System.Windows.Forms.CheckBox chkoutstationemployee;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode1;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private CalendarColumn Column3;
        private TimeFormat.TimeFormatColumn InTime;
        private CalendarColumn Column5;
        private TimeFormat.TimeFormatColumn OutTime;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn MachineId;
    }
}