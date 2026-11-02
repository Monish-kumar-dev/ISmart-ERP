namespace SWOT_MFG
{
    partial class FrmOverTimeApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOverTimeApproval));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblOTHours = new System.Windows.Forms.Label();
            this.TxtOTHours = new System.Windows.Forms.TextBox();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.GrdOTProject = new SWOT_MFG.DataGridViewEx();
            this.ProjectCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ProjectName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OTHours = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.Reason = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblWorkedHours = new System.Windows.Forms.Label();
            this.TxtWorkedHrs = new System.Windows.Forms.TextBox();
            this.LblAttendanceOut = new System.Windows.Forms.Label();
            this.TxtAttendanceOut = new System.Windows.Forms.TextBox();
            this.LblAttendanceIn = new System.Windows.Forms.Label();
            this.TxtAttendanceIn = new System.Windows.Forms.TextBox();
            this.BtnApproed = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.RdBtnEmergency = new System.Windows.Forms.RadioButton();
            this.RdBtnPrior = new System.Windows.Forms.RadioButton();
            this.LblS1 = new System.Windows.Forms.Label();
            this.CmbCompansationType = new System.Windows.Forms.ComboBox();
            this.LblCompensationType = new System.Windows.Forms.Label();
            this.LblSubject = new System.Windows.Forms.Label();
            this.TxtHoursWorked = new System.Windows.Forms.TextBox();
            this.LblHoursWorked = new System.Windows.Forms.Label();
            this.LblDateofOT = new System.Windows.Forms.Label();
            this.TxtOTDate = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtRemark = new System.Windows.Forms.TextBox();
            this.LblRemark3 = new System.Windows.Forms.Label();
            this.CmbStatus = new System.Windows.Forms.ComboBox();
            this.txtRemark2 = new System.Windows.Forms.TextBox();
            this.LblRequestDate = new System.Windows.Forms.Label();
            this.txtApproved2 = new System.Windows.Forms.TextBox();
            this.txtRemark1 = new System.Windows.Forms.TextBox();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.LblRemarksReson2 = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblApprovedBy2 = new System.Windows.Forms.Label();
            this.LblStatus = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.LblRemarksReason1 = new System.Windows.Forms.Label();
            this.LblApprovedBy1 = new System.Windows.Forms.Label();
            this.LblOTFormNo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.richTxtDescription = new System.Windows.Forms.RichTextBox();
            this.TxtOTFormNo = new System.Windows.Forms.TextBox();
            this.TxtRequestDate = new System.Windows.Forms.TextBox();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtAccountYear1 = new System.Windows.Forms.TextBox();
            this.txtApproved1 = new System.Windows.Forms.TextBox();
            this.LblS6 = new System.Windows.Forms.Label();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTProject)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblOTHours);
            this.groupBox1.Controls.Add(this.TxtOTHours);
            this.groupBox1.Controls.Add(this.LblInsertRow);
            this.groupBox1.Controls.Add(this.LblDeleteRow);
            this.groupBox1.Controls.Add(this.LblHelp1);
            this.groupBox1.Controls.Add(this.GrdOTProject);
            this.groupBox1.Controls.Add(this.LblWorkedHours);
            this.groupBox1.Controls.Add(this.TxtWorkedHrs);
            this.groupBox1.Controls.Add(this.LblAttendanceOut);
            this.groupBox1.Controls.Add(this.TxtAttendanceOut);
            this.groupBox1.Controls.Add(this.LblAttendanceIn);
            this.groupBox1.Controls.Add(this.TxtAttendanceIn);
            this.groupBox1.Controls.Add(this.BtnApproed);
            this.groupBox1.Controls.Add(this.LblMandatory);
            this.groupBox1.Controls.Add(this.RdBtnEmergency);
            this.groupBox1.Controls.Add(this.RdBtnPrior);
            this.groupBox1.Controls.Add(this.LblS1);
            this.groupBox1.Controls.Add(this.CmbCompansationType);
            this.groupBox1.Controls.Add(this.LblCompensationType);
            this.groupBox1.Controls.Add(this.LblSubject);
            this.groupBox1.Controls.Add(this.TxtHoursWorked);
            this.groupBox1.Controls.Add(this.LblHoursWorked);
            this.groupBox1.Controls.Add(this.LblDateofOT);
            this.groupBox1.Controls.Add(this.TxtOTDate);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.txtRemark);
            this.groupBox1.Controls.Add(this.LblRemark3);
            this.groupBox1.Controls.Add(this.CmbStatus);
            this.groupBox1.Controls.Add(this.txtRemark2);
            this.groupBox1.Controls.Add(this.LblRequestDate);
            this.groupBox1.Controls.Add(this.txtApproved2);
            this.groupBox1.Controls.Add(this.txtRemark1);
            this.groupBox1.Controls.Add(this.TxtEmployeeCode);
            this.groupBox1.Controls.Add(this.LblEmployeeCode);
            this.groupBox1.Controls.Add(this.LblRemarksReson2);
            this.groupBox1.Controls.Add(this.TxtEmployeeName);
            this.groupBox1.Controls.Add(this.LblApprovedBy2);
            this.groupBox1.Controls.Add(this.LblStatus);
            this.groupBox1.Controls.Add(this.LblEmployeeName);
            this.groupBox1.Controls.Add(this.LblRemarksReason1);
            this.groupBox1.Controls.Add(this.LblApprovedBy1);
            this.groupBox1.Controls.Add(this.LblOTFormNo);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.richTxtDescription);
            this.groupBox1.Controls.Add(this.TxtOTFormNo);
            this.groupBox1.Controls.Add(this.TxtRequestDate);
            this.groupBox1.Controls.Add(this.TxtEntryDate);
            this.groupBox1.Controls.Add(this.TxtEntryNo);
            this.groupBox1.Controls.Add(this.TxtAccountYear1);
            this.groupBox1.Controls.Add(this.txtApproved1);
            this.groupBox1.Controls.Add(this.LblS6);
            this.groupBox1.Location = new System.Drawing.Point(6, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(818, 592);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblOTHours
            // 
            this.LblOTHours.AutoSize = true;
            this.LblOTHours.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOTHours.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblOTHours.Location = new System.Drawing.Point(517, 380);
            this.LblOTHours.Name = "LblOTHours";
            this.LblOTHours.Size = new System.Drawing.Size(71, 18);
            this.LblOTHours.TabIndex = 140;
            this.LblOTHours.Text = "OT Hours :";
            // 
            // TxtOTHours
            // 
            this.TxtOTHours.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTHours.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTHours.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTHours.Location = new System.Drawing.Point(596, 376);
            this.TxtOTHours.MaxLength = 100;
            this.TxtOTHours.Name = "TxtOTHours";
            this.TxtOTHours.ReadOnly = true;
            this.TxtOTHours.Size = new System.Drawing.Size(125, 26);
            this.TxtOTHours.TabIndex = 13;
            this.TxtOTHours.Tag = "";
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(354, 156);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(150, 18);
            this.LblInsertRow.TabIndex = 137;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(632, 156);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 138;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(107, 155);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 136;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // GrdOTProject
            // 
            this.GrdOTProject.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdOTProject.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdOTProject.ColumnHeadersHeight = 40;
            this.GrdOTProject.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdOTProject.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ProjectCode,
            this.ProjectName,
            this.OTHours,
            this.Reason});
            this.GrdOTProject.Location = new System.Drawing.Point(34, 175);
            this.GrdOTProject.Name = "GrdOTProject";
            this.GrdOTProject.RowHeadersWidth = 70;
            this.GrdOTProject.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdOTProject.Size = new System.Drawing.Size(751, 165);
            this.GrdOTProject.TabIndex = 9;
            this.GrdOTProject.Tag = "SSSS";
            this.GrdOTProject.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellEnter);
            this.GrdOTProject.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellLeave);
            this.GrdOTProject.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellValidated);
            this.GrdOTProject.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdOTProject_RowsAdded);
            this.GrdOTProject.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdOTProject_RowsRemoved);
            this.GrdOTProject.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdOTProject_KeyDown);
            // 
            // ProjectCode
            // 
            this.ProjectCode.HeaderText = "Project Code";
            this.ProjectCode.Name = "ProjectCode";
            this.ProjectCode.ReadOnly = true;
            this.ProjectCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ProjectCode.Width = 150;
            // 
            // ProjectName
            // 
            this.ProjectName.HeaderText = "Project Name";
            this.ProjectName.Name = "ProjectName";
            this.ProjectName.ReadOnly = true;
            this.ProjectName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ProjectName.Width = 200;
            // 
            // OTHours
            // 
            this.OTHours.HeaderText = "OT Hours";
            this.OTHours.Name = "OTHours";
            // 
            // Reason
            // 
            this.Reason.HeaderText = "Reason";
            this.Reason.Name = "Reason";
            this.Reason.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Reason.Width = 225;
            // 
            // LblWorkedHours
            // 
            this.LblWorkedHours.AutoSize = true;
            this.LblWorkedHours.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblWorkedHours.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblWorkedHours.Location = new System.Drawing.Point(38, 380);
            this.LblWorkedHours.Name = "LblWorkedHours";
            this.LblWorkedHours.Size = new System.Drawing.Size(102, 18);
            this.LblWorkedHours.TabIndex = 133;
            this.LblWorkedHours.Text = "Worked Hours :";
            // 
            // TxtWorkedHrs
            // 
            this.TxtWorkedHrs.BackColor = System.Drawing.SystemColors.Window;
            this.TxtWorkedHrs.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkedHrs.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWorkedHrs.Location = new System.Drawing.Point(146, 376);
            this.TxtWorkedHrs.MaxLength = 100;
            this.TxtWorkedHrs.Name = "TxtWorkedHrs";
            this.TxtWorkedHrs.ReadOnly = true;
            this.TxtWorkedHrs.Size = new System.Drawing.Size(125, 26);
            this.TxtWorkedHrs.TabIndex = 12;
            this.TxtWorkedHrs.Tag = "";
            this.TxtWorkedHrs.TextChanged += new System.EventHandler(this.TxtWorkedHrs_TextChanged);
            // 
            // LblAttendanceOut
            // 
            this.LblAttendanceOut.AutoSize = true;
            this.LblAttendanceOut.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceOut.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAttendanceOut.Location = new System.Drawing.Point(475, 348);
            this.LblAttendanceOut.Name = "LblAttendanceOut";
            this.LblAttendanceOut.Size = new System.Drawing.Size(113, 18);
            this.LblAttendanceOut.TabIndex = 131;
            this.LblAttendanceOut.Text = "Attendance Out :";
            // 
            // TxtAttendanceOut
            // 
            this.TxtAttendanceOut.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAttendanceOut.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAttendanceOut.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAttendanceOut.Location = new System.Drawing.Point(596, 344);
            this.TxtAttendanceOut.MaxLength = 100;
            this.TxtAttendanceOut.Name = "TxtAttendanceOut";
            this.TxtAttendanceOut.ReadOnly = true;
            this.TxtAttendanceOut.Size = new System.Drawing.Size(125, 26);
            this.TxtAttendanceOut.TabIndex = 11;
            this.TxtAttendanceOut.Tag = "";
            // 
            // LblAttendanceIn
            // 
            this.LblAttendanceIn.AutoSize = true;
            this.LblAttendanceIn.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceIn.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAttendanceIn.Location = new System.Drawing.Point(39, 348);
            this.LblAttendanceIn.Name = "LblAttendanceIn";
            this.LblAttendanceIn.Size = new System.Drawing.Size(102, 18);
            this.LblAttendanceIn.TabIndex = 129;
            this.LblAttendanceIn.Text = "Attendance In :";
            // 
            // TxtAttendanceIn
            // 
            this.TxtAttendanceIn.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAttendanceIn.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAttendanceIn.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAttendanceIn.Location = new System.Drawing.Point(146, 344);
            this.TxtAttendanceIn.MaxLength = 100;
            this.TxtAttendanceIn.Name = "TxtAttendanceIn";
            this.TxtAttendanceIn.ReadOnly = true;
            this.TxtAttendanceIn.Size = new System.Drawing.Size(125, 26);
            this.TxtAttendanceIn.TabIndex = 10;
            this.TxtAttendanceIn.Tag = "";
            // 
            // BtnApproed
            // 
            this.BtnApproed.BackColor = System.Drawing.Color.White;
            this.BtnApproed.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnApproed.BackgroundImage")));
            this.BtnApproed.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnApproed.ForeColor = System.Drawing.Color.White;
            this.BtnApproed.Location = new System.Drawing.Point(254, 552);
            this.BtnApproed.Name = "BtnApproed";
            this.BtnApproed.Size = new System.Drawing.Size(102, 34);
            this.BtnApproed.TabIndex = 19;
            this.BtnApproed.Text = "&Approved";
            this.BtnApproed.UseVisualStyleBackColor = false;
            this.BtnApproed.Click += new System.EventHandler(this.BtnApproed_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(670, 543);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 126;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // RdBtnEmergency
            // 
            this.RdBtnEmergency.AutoSize = true;
            this.RdBtnEmergency.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdBtnEmergency.Location = new System.Drawing.Point(189, 136);
            this.RdBtnEmergency.Name = "RdBtnEmergency";
            this.RdBtnEmergency.Size = new System.Drawing.Size(148, 22);
            this.RdBtnEmergency.TabIndex = 7;
            this.RdBtnEmergency.Text = "Emergency Purpose";
            this.RdBtnEmergency.UseVisualStyleBackColor = true;
            // 
            // RdBtnPrior
            // 
            this.RdBtnPrior.AutoSize = true;
            this.RdBtnPrior.Checked = true;
            this.RdBtnPrior.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdBtnPrior.Location = new System.Drawing.Point(53, 136);
            this.RdBtnPrior.Name = "RdBtnPrior";
            this.RdBtnPrior.Size = new System.Drawing.Size(115, 22);
            this.RdBtnPrior.TabIndex = 6;
            this.RdBtnPrior.TabStop = true;
            this.RdBtnPrior.Text = "Prior Approval";
            this.RdBtnPrior.UseVisualStyleBackColor = true;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(789, 133);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 125;
            this.LblS1.Text = "*";
            // 
            // CmbCompansationType
            // 
            this.CmbCompansationType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbCompansationType.FormattingEnabled = true;
            this.CmbCompansationType.Items.AddRange(new object[] {
            "Paid Over Time",
            "Compensatory Time Off"});
            this.CmbCompansationType.Location = new System.Drawing.Point(585, 128);
            this.CmbCompansationType.Name = "CmbCompansationType";
            this.CmbCompansationType.Size = new System.Drawing.Size(200, 26);
            this.CmbCompansationType.TabIndex = 8;
            this.CmbCompansationType.Tag = "S Compensation Type";
            this.CmbCompansationType.SelectedIndexChanged += new System.EventHandler(this.CmbCompansationType_SelectedIndexChanged);
            // 
            // LblCompensationType
            // 
            this.LblCompensationType.AutoSize = true;
            this.LblCompensationType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCompensationType.Location = new System.Drawing.Point(440, 133);
            this.LblCompensationType.Name = "LblCompensationType";
            this.LblCompensationType.Size = new System.Drawing.Size(136, 18);
            this.LblCompensationType.TabIndex = 123;
            this.LblCompensationType.Text = "Compensation Type :";
            // 
            // LblSubject
            // 
            this.LblSubject.AutoSize = true;
            this.LblSubject.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubject.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSubject.Location = new System.Drawing.Point(80, 174);
            this.LblSubject.Name = "LblSubject";
            this.LblSubject.Size = new System.Drawing.Size(60, 18);
            this.LblSubject.TabIndex = 122;
            this.LblSubject.Text = "Reason :";
            this.LblSubject.Visible = false;
            // 
            // TxtHoursWorked
            // 
            this.TxtHoursWorked.BackColor = System.Drawing.SystemColors.Window;
            this.TxtHoursWorked.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHoursWorked.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtHoursWorked.Location = new System.Drawing.Point(585, 94);
            this.TxtHoursWorked.MaxLength = 50;
            this.TxtHoursWorked.Name = "TxtHoursWorked";
            this.TxtHoursWorked.ReadOnly = true;
            this.TxtHoursWorked.Size = new System.Drawing.Size(100, 26);
            this.TxtHoursWorked.TabIndex = 5;
            this.TxtHoursWorked.Tag = "N OT Hours";
            this.TxtHoursWorked.TextChanged += new System.EventHandler(this.TxtHoursWorked_TextChanged);
            this.TxtHoursWorked.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtHoursWorked_KeyPress);
            this.TxtHoursWorked.Validated += new System.EventHandler(this.TxtHoursWorked_Validated);
            // 
            // LblHoursWorked
            // 
            this.LblHoursWorked.AutoSize = true;
            this.LblHoursWorked.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHoursWorked.Location = new System.Drawing.Point(508, 98);
            this.LblHoursWorked.Name = "LblHoursWorked";
            this.LblHoursWorked.Size = new System.Drawing.Size(71, 18);
            this.LblHoursWorked.TabIndex = 120;
            this.LblHoursWorked.Text = "OT Hours :";
            // 
            // LblDateofOT
            // 
            this.LblDateofOT.AutoSize = true;
            this.LblDateofOT.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDateofOT.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDateofOT.Location = new System.Drawing.Point(76, 98);
            this.LblDateofOT.Name = "LblDateofOT";
            this.LblDateofOT.Size = new System.Drawing.Size(64, 18);
            this.LblDateofOT.TabIndex = 119;
            this.LblDateofOT.Text = "OT Date :";
            // 
            // TxtOTDate
            // 
            this.TxtOTDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTDate.Location = new System.Drawing.Point(146, 94);
            this.TxtOTDate.MaxLength = 50;
            this.TxtOTDate.Name = "TxtOTDate";
            this.TxtOTDate.ReadOnly = true;
            this.TxtOTDate.Size = new System.Drawing.Size(100, 26);
            this.TxtOTDate.TabIndex = 4;
            this.TxtOTDate.Tag = "D OT Date";
            this.TxtOTDate.TextChanged += new System.EventHandler(this.TxtOTDate_TextChanged);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(354, 552);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(117, 34);
            this.BtnSubmit.TabIndex = 20;
            this.BtnSubmit.Text = "&Not Approved";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // txtRemark
            // 
            this.txtRemark.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRemark.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRemark.Location = new System.Drawing.Point(146, 482);
            this.txtRemark.Multiline = true;
            this.txtRemark.Name = "txtRemark";
            this.txtRemark.Size = new System.Drawing.Size(582, 57);
            this.txtRemark.TabIndex = 18;
            this.txtRemark.Visible = false;
            this.txtRemark.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtRemark_KeyDown);
            this.txtRemark.Leave += new System.EventHandler(this.txtRemark_Leave);
            // 
            // LblRemark3
            // 
            this.LblRemark3.AutoSize = true;
            this.LblRemark3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRemark3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblRemark3.Location = new System.Drawing.Point(13, 486);
            this.LblRemark3.Name = "LblRemark3";
            this.LblRemark3.Size = new System.Drawing.Size(125, 18);
            this.LblRemark3.TabIndex = 113;
            this.LblRemark3.Text = "Remarks / Reason :";
            this.LblRemark3.Visible = false;
            // 
            // CmbStatus
            // 
            this.CmbStatus.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbStatus.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbStatus.FormattingEnabled = true;
            this.CmbStatus.Items.AddRange(new object[] {
            "Approved",
            "Not-Approved"});
            this.CmbStatus.Location = new System.Drawing.Point(324, 497);
            this.CmbStatus.Name = "CmbStatus";
            this.CmbStatus.Size = new System.Drawing.Size(125, 26);
            this.CmbStatus.TabIndex = 14;
            this.CmbStatus.Tag = "";
            this.CmbStatus.Visible = false;
            // 
            // txtRemark2
            // 
            this.txtRemark2.BackColor = System.Drawing.SystemColors.Window;
            this.txtRemark2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRemark2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRemark2.Location = new System.Drawing.Point(596, 445);
            this.txtRemark2.MaxLength = 100;
            this.txtRemark2.Name = "txtRemark2";
            this.txtRemark2.Size = new System.Drawing.Size(200, 26);
            this.txtRemark2.TabIndex = 17;
            this.txtRemark2.Tag = "";
            this.txtRemark2.Visible = false;
            // 
            // LblRequestDate
            // 
            this.LblRequestDate.AutoSize = true;
            this.LblRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestDate.Location = new System.Drawing.Point(482, 24);
            this.LblRequestDate.Name = "LblRequestDate";
            this.LblRequestDate.Size = new System.Drawing.Size(98, 18);
            this.LblRequestDate.TabIndex = 74;
            this.LblRequestDate.Text = "Request Date :";
            // 
            // txtApproved2
            // 
            this.txtApproved2.BackColor = System.Drawing.SystemColors.Window;
            this.txtApproved2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtApproved2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtApproved2.Location = new System.Drawing.Point(146, 445);
            this.txtApproved2.MaxLength = 100;
            this.txtApproved2.Name = "txtApproved2";
            this.txtApproved2.ReadOnly = true;
            this.txtApproved2.Size = new System.Drawing.Size(125, 26);
            this.txtApproved2.TabIndex = 16;
            this.txtApproved2.Tag = "";
            this.txtApproved2.Visible = false;
            // 
            // txtRemark1
            // 
            this.txtRemark1.BackColor = System.Drawing.SystemColors.Window;
            this.txtRemark1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRemark1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRemark1.Location = new System.Drawing.Point(596, 409);
            this.txtRemark1.MaxLength = 100;
            this.txtRemark1.Name = "txtRemark1";
            this.txtRemark1.Size = new System.Drawing.Size(200, 26);
            this.txtRemark1.TabIndex = 15;
            this.txtRemark1.Tag = "";
            this.txtRemark1.Visible = false;
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(146, 57);
            this.TxtEmployeeCode.MaxLength = 50;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 2;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(27, 60);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(112, 18);
            this.LblEmployeeCode.TabIndex = 69;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // LblRemarksReson2
            // 
            this.LblRemarksReson2.AutoSize = true;
            this.LblRemarksReson2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRemarksReson2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblRemarksReson2.Location = new System.Drawing.Point(463, 449);
            this.LblRemarksReson2.Name = "LblRemarksReson2";
            this.LblRemarksReson2.Size = new System.Drawing.Size(125, 18);
            this.LblRemarksReson2.TabIndex = 105;
            this.LblRemarksReson2.Text = "Remarks / Reason :";
            this.LblRemarksReson2.Visible = false;
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(585, 57);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 3;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // LblApprovedBy2
            // 
            this.LblApprovedBy2.AutoSize = true;
            this.LblApprovedBy2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblApprovedBy2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblApprovedBy2.Location = new System.Drawing.Point(46, 449);
            this.LblApprovedBy2.Name = "LblApprovedBy2";
            this.LblApprovedBy2.Size = new System.Drawing.Size(94, 18);
            this.LblApprovedBy2.TabIndex = 104;
            this.LblApprovedBy2.Text = "Approved By :";
            this.LblApprovedBy2.Visible = false;
            // 
            // LblStatus
            // 
            this.LblStatus.AutoSize = true;
            this.LblStatus.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStatus.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblStatus.Location = new System.Drawing.Point(266, 500);
            this.LblStatus.Name = "LblStatus";
            this.LblStatus.Size = new System.Drawing.Size(53, 18);
            this.LblStatus.TabIndex = 103;
            this.LblStatus.Text = "Status :";
            this.LblStatus.Visible = false;
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(462, 61);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblEmployeeName.TabIndex = 70;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // LblRemarksReason1
            // 
            this.LblRemarksReason1.AutoSize = true;
            this.LblRemarksReason1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRemarksReason1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblRemarksReason1.Location = new System.Drawing.Point(463, 411);
            this.LblRemarksReason1.Name = "LblRemarksReason1";
            this.LblRemarksReason1.Size = new System.Drawing.Size(125, 18);
            this.LblRemarksReason1.TabIndex = 102;
            this.LblRemarksReason1.Text = "Remarks / Reason :";
            this.LblRemarksReason1.Visible = false;
            // 
            // LblApprovedBy1
            // 
            this.LblApprovedBy1.AutoSize = true;
            this.LblApprovedBy1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblApprovedBy1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblApprovedBy1.Location = new System.Drawing.Point(46, 411);
            this.LblApprovedBy1.Name = "LblApprovedBy1";
            this.LblApprovedBy1.Size = new System.Drawing.Size(94, 18);
            this.LblApprovedBy1.TabIndex = 101;
            this.LblApprovedBy1.Text = "Approved By :";
            this.LblApprovedBy1.Visible = false;
            // 
            // LblOTFormNo
            // 
            this.LblOTFormNo.AutoSize = true;
            this.LblOTFormNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOTFormNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblOTFormNo.Location = new System.Drawing.Point(51, 24);
            this.LblOTFormNo.Name = "LblOTFormNo";
            this.LblOTFormNo.Size = new System.Drawing.Size(88, 18);
            this.LblOTFormNo.TabIndex = 73;
            this.LblOTFormNo.Text = "OT Form No :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(463, 552);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(101, 34);
            this.BtnCancel.TabIndex = 21;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // richTxtDescription
            // 
            this.richTxtDescription.BackColor = System.Drawing.SystemColors.Window;
            this.richTxtDescription.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.richTxtDescription.Location = new System.Drawing.Point(146, 175);
            this.richTxtDescription.Name = "richTxtDescription";
            this.richTxtDescription.ReadOnly = true;
            this.richTxtDescription.Size = new System.Drawing.Size(608, 157);
            this.richTxtDescription.TabIndex = 9;
            this.richTxtDescription.Tag = "";
            this.richTxtDescription.Text = "";
            this.richTxtDescription.Visible = false;
            this.richTxtDescription.KeyDown += new System.Windows.Forms.KeyEventHandler(this.richTxtDescription_KeyDown);
            this.richTxtDescription.Leave += new System.EventHandler(this.richTxtDescription_Leave);
            // 
            // TxtOTFormNo
            // 
            this.TxtOTFormNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTFormNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTFormNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTFormNo.Location = new System.Drawing.Point(146, 21);
            this.TxtOTFormNo.MaxLength = 50;
            this.TxtOTFormNo.Name = "TxtOTFormNo";
            this.TxtOTFormNo.ReadOnly = true;
            this.TxtOTFormNo.Size = new System.Drawing.Size(125, 26);
            this.TxtOTFormNo.TabIndex = 0;
            this.TxtOTFormNo.Tag = "S OT Form No";
            // 
            // TxtRequestDate
            // 
            this.TxtRequestDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRequestDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestDate.Location = new System.Drawing.Point(585, 20);
            this.TxtRequestDate.MaxLength = 100;
            this.TxtRequestDate.Name = "TxtRequestDate";
            this.TxtRequestDate.ReadOnly = true;
            this.TxtRequestDate.Size = new System.Drawing.Size(100, 26);
            this.TxtRequestDate.TabIndex = 1;
            this.TxtRequestDate.Tag = "D Request Date";
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(585, 20);
            this.TxtEntryDate.MaxLength = 100;
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.Size = new System.Drawing.Size(100, 26);
            this.TxtEntryDate.TabIndex = 93;
            this.TxtEntryDate.Tag = "D Leave Approval Date";
            this.TxtEntryDate.Visible = false;
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(146, 21);
            this.TxtEntryNo.MaxLength = 50;
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(66, 26);
            this.TxtEntryNo.TabIndex = 92;
            this.TxtEntryNo.Tag = "S Leave Approval No";
            this.TxtEntryNo.Visible = false;
            // 
            // TxtAccountYear1
            // 
            this.TxtAccountYear1.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear1.Location = new System.Drawing.Point(240, 21);
            this.TxtAccountYear1.MaxLength = 50;
            this.TxtAccountYear1.Name = "TxtAccountYear1";
            this.TxtAccountYear1.ReadOnly = true;
            this.TxtAccountYear1.Size = new System.Drawing.Size(29, 26);
            this.TxtAccountYear1.TabIndex = 96;
            this.TxtAccountYear1.Tag = "S Leave Approval Year";
            this.TxtAccountYear1.Visible = false;
            // 
            // txtApproved1
            // 
            this.txtApproved1.BackColor = System.Drawing.SystemColors.Window;
            this.txtApproved1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtApproved1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtApproved1.Location = new System.Drawing.Point(146, 409);
            this.txtApproved1.MaxLength = 100;
            this.txtApproved1.Name = "txtApproved1";
            this.txtApproved1.ReadOnly = true;
            this.txtApproved1.Size = new System.Drawing.Size(125, 26);
            this.txtApproved1.TabIndex = 14;
            this.txtApproved1.Tag = "";
            this.txtApproved1.Visible = false;
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(455, 500);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(15, 18);
            this.LblS6.TabIndex = 117;
            this.LblS6.Text = "*";
            this.LblS6.Visible = false;
            // 
            // FrmOverTimeApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(831, 597);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOverTimeApproval";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "OT Approval";
            this.TopMost = true;
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOverTimeApproval_FormClosing);
            this.Load += new System.EventHandler(this.FrmOverTimeApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOverTimeApproval_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTProject)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtAccountYear1;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label LblOTFormNo;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblRequestDate;
        private System.Windows.Forms.TextBox TxtRequestDate;
        private System.Windows.Forms.TextBox TxtOTFormNo;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtRemark;
        private System.Windows.Forms.Label LblRemark3;
        private System.Windows.Forms.ComboBox CmbStatus;
        private System.Windows.Forms.TextBox txtRemark2;
        private System.Windows.Forms.TextBox txtApproved2;
        private System.Windows.Forms.TextBox txtRemark1;
        private System.Windows.Forms.TextBox txtApproved1;
        private System.Windows.Forms.Label LblRemarksReson2;
        private System.Windows.Forms.Label LblApprovedBy2;
        private System.Windows.Forms.Label LblStatus;
        private System.Windows.Forms.Label LblRemarksReason1;
        private System.Windows.Forms.Label LblApprovedBy1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.RichTextBox richTxtDescription;
        private System.Windows.Forms.TextBox TxtHoursWorked;
        private System.Windows.Forms.Label LblHoursWorked;
        private System.Windows.Forms.Label LblDateofOT;
        private System.Windows.Forms.TextBox TxtOTDate;
        private System.Windows.Forms.Label LblSubject;
        private System.Windows.Forms.Label LblCompensationType;
        private System.Windows.Forms.ComboBox CmbCompansationType;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.RadioButton RdBtnEmergency;
        private System.Windows.Forms.RadioButton RdBtnPrior;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnApproed;
        private System.Windows.Forms.Label LblWorkedHours;
        private System.Windows.Forms.TextBox TxtWorkedHrs;
        private System.Windows.Forms.Label LblAttendanceOut;
        private System.Windows.Forms.TextBox TxtAttendanceOut;
        private System.Windows.Forms.Label LblAttendanceIn;
        private System.Windows.Forms.TextBox TxtAttendanceIn;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private DataGridViewEx GrdOTProject;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProjectCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProjectName;
        private TimeFormat.TimeFormatColumn OTHours;
        private System.Windows.Forms.DataGridViewTextBoxColumn Reason;
        private System.Windows.Forms.Label LblOTHours;
        private System.Windows.Forms.TextBox TxtOTHours;

    }
}