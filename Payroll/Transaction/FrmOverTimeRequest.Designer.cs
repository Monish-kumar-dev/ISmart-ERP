namespace SWOT_MFG
{
    partial class FrmOverTimeRequest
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOverTimeRequest));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpOverTimeForm = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.RdBtnEmergency = new System.Windows.Forms.RadioButton();
            this.RdBtnPrior = new System.Windows.Forms.RadioButton();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbCompansationType = new System.Windows.Forms.ComboBox();
            this.LblCompensationType = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtHoursWorked = new System.Windows.Forms.TextBox();
            this.LblHoursWorked = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblDateofOT = new System.Windows.Forms.Label();
            this.TxtOTDate = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblOTNo = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblRequestDate = new System.Windows.Forms.Label();
            this.TxtOTFormNo = new System.Windows.Forms.TextBox();
            this.TxtRequestDate = new System.Windows.Forms.TextBox();
            this.GrdOTProject = new SWOT_MFG.DataGridViewEx();
            this.ProjectCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ProjectName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OTHours = new SWOT_MFG.TimeFormat.TimeFormatColumn();
            this.Reason = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblS3 = new System.Windows.Forms.Label();
            this.richTxtDescription = new System.Windows.Forms.RichTextBox();
            this.LblSubject = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSOTFormNo = new System.Windows.Forms.Label();
            this.TxtSOTFormNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdOTForm = new SWOT_MFG.DataGridViewEx();
            this.OTFormNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.RequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OTDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.HoursWorked = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpOverTimeForm.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTProject)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTForm)).BeginInit();
            this.SuspendLayout();
            // 
            // TpOverTimeForm
            // 
            this.TpOverTimeForm.Controls.Add(this.Add);
            this.TpOverTimeForm.Controls.Add(this.Edit);
            this.TpOverTimeForm.Location = new System.Drawing.Point(3, 3);
            this.TpOverTimeForm.Name = "TpOverTimeForm";
            this.TpOverTimeForm.SelectedIndex = 0;
            this.TpOverTimeForm.Size = new System.Drawing.Size(812, 484);
            this.TpOverTimeForm.TabIndex = 0;
            this.TpOverTimeForm.SelectedIndexChanged += new System.EventHandler(this.TpResignationForm_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblInsertRow);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.RdBtnEmergency);
            this.Add.Controls.Add(this.RdBtnPrior);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CmbCompansationType);
            this.Add.Controls.Add(this.LblCompensationType);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtHoursWorked);
            this.Add.Controls.Add(this.LblHoursWorked);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.LblDateofOT);
            this.Add.Controls.Add(this.TxtOTDate);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblOTNo);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.LblRequestDate);
            this.Add.Controls.Add(this.TxtOTFormNo);
            this.Add.Controls.Add(this.TxtRequestDate);
            this.Add.Controls.Add(this.GrdOTProject);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.richTxtDescription);
            this.Add.Controls.Add(this.LblSubject);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(804, 453);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(339, 168);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(150, 18);
            this.LblInsertRow.TabIndex = 133;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(617, 168);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 134;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(92, 167);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 132;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // RdBtnEmergency
            // 
            this.RdBtnEmergency.AutoSize = true;
            this.RdBtnEmergency.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdBtnEmergency.Location = new System.Drawing.Point(185, 141);
            this.RdBtnEmergency.Name = "RdBtnEmergency";
            this.RdBtnEmergency.Size = new System.Drawing.Size(148, 22);
            this.RdBtnEmergency.TabIndex = 9;
            this.RdBtnEmergency.Text = "Emergency Purpose";
            this.RdBtnEmergency.UseVisualStyleBackColor = true;
            // 
            // RdBtnPrior
            // 
            this.RdBtnPrior.AutoSize = true;
            this.RdBtnPrior.Checked = true;
            this.RdBtnPrior.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.RdBtnPrior.Location = new System.Drawing.Point(49, 141);
            this.RdBtnPrior.Name = "RdBtnPrior";
            this.RdBtnPrior.Size = new System.Drawing.Size(115, 22);
            this.RdBtnPrior.TabIndex = 8;
            this.RdBtnPrior.TabStop = true;
            this.RdBtnPrior.Text = "Prior Approval";
            this.RdBtnPrior.UseVisualStyleBackColor = true;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(761, 143);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 130;
            this.label1.Text = "*";
            // 
            // CmbCompansationType
            // 
            this.CmbCompansationType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCompansationType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbCompansationType.FormattingEnabled = true;
            this.CmbCompansationType.Items.AddRange(new object[] {
            "Paid Over Time",
            "Compensatory Time Off"});
            this.CmbCompansationType.Location = new System.Drawing.Point(557, 138);
            this.CmbCompansationType.Name = "CmbCompansationType";
            this.CmbCompansationType.Size = new System.Drawing.Size(200, 26);
            this.CmbCompansationType.TabIndex = 10;
            this.CmbCompansationType.Tag = "S Compensation Type";
            this.CmbCompansationType.SelectedIndexChanged += new System.EventHandler(this.CmbCompansationType_SelectedIndexChanged);
            // 
            // LblCompensationType
            // 
            this.LblCompensationType.AutoSize = true;
            this.LblCompensationType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCompensationType.Location = new System.Drawing.Point(417, 142);
            this.LblCompensationType.Name = "LblCompensationType";
            this.LblCompensationType.Size = new System.Drawing.Size(136, 18);
            this.LblCompensationType.TabIndex = 128;
            this.LblCompensationType.Text = "Compensation Type :";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(280, 102);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 50;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(663, 104);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 49;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(257, 104);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 48;
            this.LblS1.Text = "*";
            // 
            // TxtHoursWorked
            // 
            this.TxtHoursWorked.BackColor = System.Drawing.SystemColors.Window;
            this.TxtHoursWorked.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtHoursWorked.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtHoursWorked.Location = new System.Drawing.Point(557, 100);
            this.TxtHoursWorked.MaxLength = 50;
            this.TxtHoursWorked.Name = "TxtHoursWorked";
            this.TxtHoursWorked.ReadOnly = true;
            this.TxtHoursWorked.Size = new System.Drawing.Size(100, 26);
            this.TxtHoursWorked.TabIndex = 7;
            this.TxtHoursWorked.Tag = "N OT Hours";
            this.TxtHoursWorked.TextChanged += new System.EventHandler(this.TxtHoursWorked_TextChanged);
            this.TxtHoursWorked.Enter += new System.EventHandler(this.TxtHoursWorked_Enter);
            this.TxtHoursWorked.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtHoursWorked_KeyPress);
            this.TxtHoursWorked.Validated += new System.EventHandler(this.TxtHoursWorked_Validated);
            // 
            // LblHoursWorked
            // 
            this.LblHoursWorked.AutoSize = true;
            this.LblHoursWorked.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHoursWorked.Location = new System.Drawing.Point(482, 104);
            this.LblHoursWorked.Name = "LblHoursWorked";
            this.LblHoursWorked.Size = new System.Drawing.Size(71, 18);
            this.LblHoursWorked.TabIndex = 46;
            this.LblHoursWorked.Text = "OT Hours :";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(228, 100);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 6;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // LblDateofOT
            // 
            this.LblDateofOT.AutoSize = true;
            this.LblDateofOT.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDateofOT.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDateofOT.Location = new System.Drawing.Point(79, 104);
            this.LblDateofOT.Name = "LblDateofOT";
            this.LblDateofOT.Size = new System.Drawing.Size(64, 18);
            this.LblDateofOT.TabIndex = 44;
            this.LblDateofOT.Text = "OT Date :";
            // 
            // TxtOTDate
            // 
            this.TxtOTDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTDate.Location = new System.Drawing.Point(149, 100);
            this.TxtOTDate.MaxLength = 50;
            this.TxtOTDate.Name = "TxtOTDate";
            this.TxtOTDate.Size = new System.Drawing.Size(100, 26);
            this.TxtOTDate.TabIndex = 5;
            this.TxtOTDate.Tag = "D OT Date";
            this.TxtOTDate.TextChanged += new System.EventHandler(this.TxtOTDate_TextChanged);
            this.TxtOTDate.Enter += new System.EventHandler(this.TxtOTDate_Enter);
            this.TxtOTDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOTDate_KeyPress);
            this.TxtOTDate.Leave += new System.EventHandler(this.TxtOTDate_Leave);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(654, 411);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(302, 403);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 12;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(403, 403);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 13;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(206, 21);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(68, 26);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "S Leave Request No";
            // 
            // LblOTNo
            // 
            this.LblOTNo.AutoSize = true;
            this.LblOTNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOTNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblOTNo.Location = new System.Drawing.Point(54, 25);
            this.LblOTNo.Name = "LblOTNo";
            this.LblOTNo.Size = new System.Drawing.Size(88, 18);
            this.LblOTNo.TabIndex = 17;
            this.LblOTNo.Text = "OT Form No :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(436, 64);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblEmployeeName.TabIndex = 14;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(557, 61);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 4;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(30, 63);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(112, 18);
            this.LblEmployeeCode.TabIndex = 13;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(149, 61);
            this.TxtEmployeeCode.MaxLength = 50;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 3;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            // 
            // LblRequestDate
            // 
            this.LblRequestDate.AutoSize = true;
            this.LblRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestDate.Location = new System.Drawing.Point(456, 24);
            this.LblRequestDate.Name = "LblRequestDate";
            this.LblRequestDate.Size = new System.Drawing.Size(98, 18);
            this.LblRequestDate.TabIndex = 18;
            this.LblRequestDate.Text = "Request Date :";
            // 
            // TxtOTFormNo
            // 
            this.TxtOTFormNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOTFormNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOTFormNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOTFormNo.Location = new System.Drawing.Point(149, 21);
            this.TxtOTFormNo.MaxLength = 50;
            this.TxtOTFormNo.Name = "TxtOTFormNo";
            this.TxtOTFormNo.ReadOnly = true;
            this.TxtOTFormNo.Size = new System.Drawing.Size(57, 26);
            this.TxtOTFormNo.TabIndex = 0;
            this.TxtOTFormNo.Tag = "S OT Form No";
            // 
            // TxtRequestDate
            // 
            this.TxtRequestDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRequestDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestDate.Location = new System.Drawing.Point(557, 20);
            this.TxtRequestDate.MaxLength = 100;
            this.TxtRequestDate.Name = "TxtRequestDate";
            this.TxtRequestDate.ReadOnly = true;
            this.TxtRequestDate.Size = new System.Drawing.Size(100, 26);
            this.TxtRequestDate.TabIndex = 2;
            this.TxtRequestDate.Tag = "D Request Date";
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
            this.GrdOTProject.Location = new System.Drawing.Point(27, 188);
            this.GrdOTProject.Name = "GrdOTProject";
            this.GrdOTProject.RowHeadersWidth = 70;
            this.GrdOTProject.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdOTProject.Size = new System.Drawing.Size(751, 201);
            this.GrdOTProject.TabIndex = 11;
            this.GrdOTProject.Tag = "SSSS";
            this.GrdOTProject.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellDoubleClick);
            this.GrdOTProject.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellEnter);
            this.GrdOTProject.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellLeave);
            this.GrdOTProject.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOTProject_CellValidated);
            this.GrdOTProject.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdOTProject_RowsAdded);
            this.GrdOTProject.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdOTProject_RowsRemoved);
            this.GrdOTProject.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdOTProject_KeyDown);
            this.GrdOTProject.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdOTProject_KeyPress);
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
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(761, 185);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 38;
            this.LblS3.Text = "*";
            this.LblS3.Visible = false;
            // 
            // richTxtDescription
            // 
            this.richTxtDescription.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.richTxtDescription.Location = new System.Drawing.Point(149, 188);
            this.richTxtDescription.Name = "richTxtDescription";
            this.richTxtDescription.Size = new System.Drawing.Size(608, 201);
            this.richTxtDescription.TabIndex = 11;
            this.richTxtDescription.Tag = "";
            this.richTxtDescription.Text = "";
            this.richTxtDescription.Visible = false;
            this.richTxtDescription.KeyDown += new System.Windows.Forms.KeyEventHandler(this.richTxtDescription_KeyDown);
            this.richTxtDescription.Leave += new System.EventHandler(this.richTxtDescription_Leave);
            // 
            // LblSubject
            // 
            this.LblSubject.AutoSize = true;
            this.LblSubject.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubject.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSubject.Location = new System.Drawing.Point(83, 184);
            this.LblSubject.Name = "LblSubject";
            this.LblSubject.Size = new System.Drawing.Size(60, 18);
            this.LblSubject.TabIndex = 23;
            this.LblSubject.Text = "Reason :";
            this.LblSubject.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSOTFormNo);
            this.Edit.Controls.Add(this.TxtSOTFormNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdOTForm);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(804, 453);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(276, 19);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 46;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(597, 20);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(20, 26);
            this.DTP4.TabIndex = 45;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(247, 17);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(20, 26);
            this.DTP3.TabIndex = 44;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            this.DTP3.Validated += new System.EventHandler(this.DTP3_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(518, 20);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 26);
            this.TxtTo.TabIndex = 43;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(168, 17);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(100, 26);
            this.TxtFrom.TabIndex = 42;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(483, 24);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(29, 18);
            this.LblTo.TabIndex = 41;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(116, 20);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(47, 18);
            this.LblFrom.TabIndex = 40;
            this.LblFrom.Text = "From :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(300, 55);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSOTFormNo
            // 
            this.LblSOTFormNo.AutoSize = true;
            this.LblSOTFormNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSOTFormNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSOTFormNo.Location = new System.Drawing.Point(73, 56);
            this.LblSOTFormNo.Name = "LblSOTFormNo";
            this.LblSOTFormNo.Size = new System.Drawing.Size(88, 18);
            this.LblSOTFormNo.TabIndex = 37;
            this.LblSOTFormNo.Text = "OT Form No :";
            // 
            // TxtSOTFormNo
            // 
            this.TxtSOTFormNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSOTFormNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSOTFormNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSOTFormNo.Location = new System.Drawing.Point(168, 53);
            this.TxtSOTFormNo.MaxLength = 50;
            this.TxtSOTFormNo.Name = "TxtSOTFormNo";
            this.TxtSOTFormNo.Size = new System.Drawing.Size(125, 26);
            this.TxtSOTFormNo.TabIndex = 36;
            this.TxtSOTFormNo.Tag = "";
            this.TxtSOTFormNo.TextChanged += new System.EventHandler(this.TxtSResignationNo_TextChanged);
            this.TxtSOTFormNo.DoubleClick += new System.EventHandler(this.TxtSOTFormNo_DoubleClick);
            this.TxtSOTFormNo.Enter += new System.EventHandler(this.TxtSResignationNo_Enter);
            this.TxtSOTFormNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSResignationNo_KeyDown);
            this.TxtSOTFormNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSResignationNo_KeyPress);
            this.TxtSOTFormNo.Leave += new System.EventHandler(this.TxtSResignationNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(654, 45);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdOTForm
            // 
            this.GrdOTForm.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdOTForm.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdOTForm.ColumnHeadersHeight = 40;
            this.GrdOTForm.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdOTForm.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.OTFormNo,
            this.RequestDate,
            this.OTDate,
            this.HoursWorked,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdOTForm.GridColor = System.Drawing.Color.Black;
            this.GrdOTForm.Location = new System.Drawing.Point(48, 89);
            this.GrdOTForm.Name = "GrdOTForm";
            this.GrdOTForm.RowHeadersWidth = 70;
            this.GrdOTForm.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdOTForm.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdOTForm.Size = new System.Drawing.Size(709, 308);
            this.GrdOTForm.TabIndex = 0;
            this.GrdOTForm.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdResignationForm_CellContentClick);
            this.GrdOTForm.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdResignationForm_RowsAdded);
            this.GrdOTForm.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdResignationForm_RowsRemoved);
            // 
            // OTFormNo
            // 
            this.OTFormNo.HeaderText = "OT Form No";
            this.OTFormNo.Name = "OTFormNo";
            this.OTFormNo.ReadOnly = true;
            this.OTFormNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OTFormNo.Width = 150;
            // 
            // RequestDate
            // 
            this.RequestDate.HeaderText = "Request Date";
            this.RequestDate.Name = "RequestDate";
            this.RequestDate.ReadOnly = true;
            this.RequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.RequestDate.Width = 125;
            // 
            // OTDate
            // 
            this.OTDate.HeaderText = "OT Date";
            this.OTDate.Name = "OTDate";
            this.OTDate.ReadOnly = true;
            this.OTDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OTDate.Width = 125;
            // 
            // HoursWorked
            // 
            this.HoursWorked.HeaderText = "Hours Worked";
            this.HoursWorked.Name = "HoursWorked";
            this.HoursWorked.ReadOnly = true;
            this.HoursWorked.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.HoursWorked.Width = 125;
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
            // FrmOverTimeRequest
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(811, 484);
            this.Controls.Add(this.TpOverTimeForm);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOverTimeRequest";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "OT Form";
            this.Activated += new System.EventHandler(this.FrmOverTimeRequest_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOverTimeRequest_FormClosing);
            this.Load += new System.EventHandler(this.FrmOverTimeRequest_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOverTimeRequest_KeyPress);
            this.TpOverTimeForm.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTProject)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOTForm)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpOverTimeForm;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.RichTextBox richTxtDescription;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblOTNo;
        private System.Windows.Forms.Label LblSubject;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblRequestDate;
        private System.Windows.Forms.TextBox TxtOTFormNo;
        private System.Windows.Forms.TextBox TxtRequestDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSOTFormNo;
        private System.Windows.Forms.TextBox TxtSOTFormNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdOTForm;
        private System.Windows.Forms.Label LblDateofOT;
        private System.Windows.Forms.TextBox TxtOTDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblHoursWorked;
        private System.Windows.Forms.TextBox TxtHoursWorked;
        private System.Windows.Forms.DataGridViewTextBoxColumn OTFormNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn RequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn OTDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn HoursWorked;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.RadioButton RdBtnEmergency;
        private System.Windows.Forms.RadioButton RdBtnPrior;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbCompansationType;
        private System.Windows.Forms.Label LblCompensationType;
        private DataGridViewEx GrdOTProject;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProjectCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProjectName;
        private TimeFormat.TimeFormatColumn OTHours;
        private System.Windows.Forms.DataGridViewTextBoxColumn Reason;
    }
}