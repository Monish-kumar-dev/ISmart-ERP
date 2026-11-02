namespace SWOT_MFG
{
    partial class FrmPermissionRequestEmp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPermissionRequestEmp));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpPermissionForm = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEntryDAte = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblS6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.LblType = new System.Windows.Forms.Label();
            this.TxtTotHours = new System.Windows.Forms.TextBox();
            this.LblTotHours = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtFromTime = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtToTime = new System.Windows.Forms.TextBox();
            this.TxtDesignation = new System.Windows.Forms.TextBox();
            this.LblDesignation = new System.Windows.Forms.Label();
            this.LblLastPermissionDate = new System.Windows.Forms.Label();
            this.TxtLastPermissionDate = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.richTxtDescription = new System.Windows.Forms.RichTextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.LblReason = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblRequestDate = new System.Windows.Forms.Label();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.TxtRequestDate = new System.Windows.Forms.TextBox();
            this.TxtDesignationCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSRequestNo = new System.Windows.Forms.Label();
            this.TxtSRequestNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdPermissionForm = new SWOT_MFG.DataGridViewEx();
            this.OTFormNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.RequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.From = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TO = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpPermissionForm.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPermissionForm)).BeginInit();
            this.SuspendLayout();
            // 
            // TpPermissionForm
            // 
            this.TpPermissionForm.Controls.Add(this.Add);
            this.TpPermissionForm.Controls.Add(this.Edit);
            this.TpPermissionForm.Location = new System.Drawing.Point(0, 2);
            this.TpPermissionForm.Name = "TpPermissionForm";
            this.TpPermissionForm.SelectedIndex = 0;
            this.TpPermissionForm.Size = new System.Drawing.Size(1038, 508);
            this.TpPermissionForm.TabIndex = 1;
            this.TpPermissionForm.SelectedIndexChanged += new System.EventHandler(this.TpPermissionForm_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.TxtEntryDAte);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.LblS4);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblS6);
            this.Add.Controls.Add(this.CmbType);
            this.Add.Controls.Add(this.LblType);
            this.Add.Controls.Add(this.TxtTotHours);
            this.Add.Controls.Add(this.LblTotHours);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtFromTime);
            this.Add.Controls.Add(this.LblFrom);
            this.Add.Controls.Add(this.LblTo);
            this.Add.Controls.Add(this.TxtToTime);
            this.Add.Controls.Add(this.TxtDesignation);
            this.Add.Controls.Add(this.LblDesignation);
            this.Add.Controls.Add(this.LblLastPermissionDate);
            this.Add.Controls.Add(this.TxtLastPermissionDate);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.richTxtDescription);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblRequestNo);
            this.Add.Controls.Add(this.LblReason);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.LblRequestDate);
            this.Add.Controls.Add(this.TxtRequestNo);
            this.Add.Controls.Add(this.TxtRequestDate);
            this.Add.Controls.Add(this.TxtDesignationCode);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1030, 477);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Enabled = false;
            this.dateTimePicker1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(780, 22);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 26);
            this.dateTimePicker1.TabIndex = 66;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(806, 27);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 65;
            this.label1.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(823, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 18);
            this.label2.TabIndex = 64;
            this.label2.Text = "(dd/MM/yyyy)";
            this.label2.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(618, 26);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(79, 18);
            this.label3.TabIndex = 63;
            this.label3.Text = "Entry Date :";
            // 
            // TxtEntryDAte
            // 
            this.TxtEntryDAte.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryDAte.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDAte.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDAte.Location = new System.Drawing.Point(700, 22);
            this.TxtEntryDAte.MaxLength = 100;
            this.TxtEntryDAte.Name = "TxtEntryDAte";
            this.TxtEntryDAte.ReadOnly = true;
            this.TxtEntryDAte.Size = new System.Drawing.Size(100, 26);
            this.TxtEntryDAte.TabIndex = 62;
            this.TxtEntryDAte.Tag = "S Request Date";
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(783, 58);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 61;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(809, 63);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 60;
            this.LblS4.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(826, 62);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 59;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(320, 93);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 58;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(294, 93);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(15, 18);
            this.LblS6.TabIndex = 57;
            this.LblS6.Text = "*";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Personal",
            "Official"});
            this.CmbType.Location = new System.Drawing.Point(165, 56);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(100, 26);
            this.CmbType.TabIndex = 56;
            this.CmbType.Tag = "S Type";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblType.Location = new System.Drawing.Point(116, 57);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(44, 18);
            this.LblType.TabIndex = 47;
            this.LblType.Text = "Type :";
            // 
            // TxtTotHours
            // 
            this.TxtTotHours.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTotHours.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotHours.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotHours.Location = new System.Drawing.Point(165, 182);
            this.TxtTotHours.MaxLength = 50;
            this.TxtTotHours.Name = "TxtTotHours";
            this.TxtTotHours.ReadOnly = true;
            this.TxtTotHours.Size = new System.Drawing.Size(125, 26);
            this.TxtTotHours.TabIndex = 9;
            this.TxtTotHours.Tag = "";
            // 
            // LblTotHours
            // 
            this.LblTotHours.AutoSize = true;
            this.LblTotHours.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotHours.Location = new System.Drawing.Point(19, 185);
            this.LblTotHours.Name = "LblTotHours";
            this.LblTotHours.Size = new System.Drawing.Size(143, 18);
            this.LblTotHours.TabIndex = 55;
            this.LblTotHours.Text = "Total Hours (HH:MM) :";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(811, 161);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 52;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(296, 153);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 51;
            this.LblS1.Text = "*";
            // 
            // TxtFromTime
            // 
            this.TxtFromTime.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFromTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromTime.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromTime.Location = new System.Drawing.Point(165, 150);
            this.TxtFromTime.MaxLength = 50;
            this.TxtFromTime.Name = "TxtFromTime";
            this.TxtFromTime.Size = new System.Drawing.Size(125, 26);
            this.TxtFromTime.TabIndex = 7;
            this.TxtFromTime.Tag = "S From";
            this.TxtFromTime.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromTime_KeyPress);
            this.TxtFromTime.Validated += new System.EventHandler(this.TxtFromTime_Validated);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(29, 153);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(133, 18);
            this.LblFrom.TabIndex = 50;
            this.LblFrom.Text = "From Hrs. (HH:MM) :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(585, 158);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(115, 18);
            this.LblTo.TabIndex = 49;
            this.LblTo.Text = "To Hrs. (HH:MM) :";
            // 
            // TxtToTime
            // 
            this.TxtToTime.BackColor = System.Drawing.SystemColors.Window;
            this.TxtToTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToTime.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToTime.Location = new System.Drawing.Point(705, 155);
            this.TxtToTime.MaxLength = 50;
            this.TxtToTime.Name = "TxtToTime";
            this.TxtToTime.Size = new System.Drawing.Size(100, 26);
            this.TxtToTime.TabIndex = 8;
            this.TxtToTime.Tag = "S From";
            this.TxtToTime.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToTime_KeyPress);
            this.TxtToTime.Validated += new System.EventHandler(this.TxtToTime_Validated);
            // 
            // TxtDesignation
            // 
            this.TxtDesignation.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDesignation.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDesignation.Enabled = false;
            this.TxtDesignation.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDesignation.Location = new System.Drawing.Point(165, 119);
            this.TxtDesignation.MaxLength = 50;
            this.TxtDesignation.Name = "TxtDesignation";
            this.TxtDesignation.Size = new System.Drawing.Size(125, 26);
            this.TxtDesignation.TabIndex = 5;
            this.TxtDesignation.Tag = "";
            // 
            // LblDesignation
            // 
            this.LblDesignation.AutoSize = true;
            this.LblDesignation.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDesignation.Location = new System.Drawing.Point(71, 123);
            this.LblDesignation.Name = "LblDesignation";
            this.LblDesignation.Size = new System.Drawing.Size(88, 18);
            this.LblDesignation.TabIndex = 46;
            this.LblDesignation.Text = "Designation :";
            // 
            // LblLastPermissionDate
            // 
            this.LblLastPermissionDate.AutoSize = true;
            this.LblLastPermissionDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLastPermissionDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLastPermissionDate.Location = new System.Drawing.Point(557, 126);
            this.LblLastPermissionDate.Name = "LblLastPermissionDate";
            this.LblLastPermissionDate.Size = new System.Drawing.Size(143, 18);
            this.LblLastPermissionDate.TabIndex = 44;
            this.LblLastPermissionDate.Text = "Last Permission Date :";
            // 
            // TxtLastPermissionDate
            // 
            this.TxtLastPermissionDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLastPermissionDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLastPermissionDate.Enabled = false;
            this.TxtLastPermissionDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLastPermissionDate.Location = new System.Drawing.Point(705, 122);
            this.TxtLastPermissionDate.MaxLength = 50;
            this.TxtLastPermissionDate.Name = "TxtLastPermissionDate";
            this.TxtLastPermissionDate.ReadOnly = true;
            this.TxtLastPermissionDate.Size = new System.Drawing.Size(100, 26);
            this.TxtLastPermissionDate.TabIndex = 6;
            this.TxtLastPermissionDate.Tag = "";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(804, 441);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(925, 217);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 38;
            this.LblS3.Text = "*";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(415, 433);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 11;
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
            this.BtnCancel.Location = new System.Drawing.Point(516, 433);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 12;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // richTxtDescription
            // 
            this.richTxtDescription.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.richTxtDescription.Location = new System.Drawing.Point(165, 217);
            this.richTxtDescription.Name = "richTxtDescription";
            this.richTxtDescription.Size = new System.Drawing.Size(781, 201);
            this.richTxtDescription.TabIndex = 10;
            this.richTxtDescription.Tag = "S Reson";
            this.richTxtDescription.Text = "";
            this.richTxtDescription.KeyDown += new System.Windows.Forms.KeyEventHandler(this.richTxtDescription_KeyDown);
            this.richTxtDescription.Leave += new System.EventHandler(this.richTxtDescription_Leave);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Enabled = false;
            this.TxtAccountYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(222, 21);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(68, 26);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "";
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblRequestNo.Location = new System.Drawing.Point(74, 25);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(87, 18);
            this.LblRequestNo.TabIndex = 17;
            this.LblRequestNo.Text = "Request No :";
            // 
            // LblReason
            // 
            this.LblReason.AutoSize = true;
            this.LblReason.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReason.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblReason.Location = new System.Drawing.Point(99, 219);
            this.LblReason.Name = "LblReason";
            this.LblReason.Size = new System.Drawing.Size(60, 18);
            this.LblReason.TabIndex = 23;
            this.LblReason.Text = "Reason :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(583, 95);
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
            this.TxtEmployeeName.Location = new System.Drawing.Point(705, 92);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 4;
            this.TxtEmployeeName.Tag = "";
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(46, 91);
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
            this.TxtEmployeeCode.Location = new System.Drawing.Point(165, 89);
            this.TxtEmployeeCode.MaxLength = 50;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 3;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            // 
            // LblRequestDate
            // 
            this.LblRequestDate.AutoSize = true;
            this.LblRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestDate.Location = new System.Drawing.Point(600, 62);
            this.LblRequestDate.Name = "LblRequestDate";
            this.LblRequestDate.Size = new System.Drawing.Size(98, 18);
            this.LblRequestDate.TabIndex = 18;
            this.LblRequestDate.Text = "Request Date :";
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRequestNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestNo.Enabled = false;
            this.TxtRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestNo.Location = new System.Drawing.Point(165, 21);
            this.TxtRequestNo.MaxLength = 50;
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.ReadOnly = true;
            this.TxtRequestNo.Size = new System.Drawing.Size(57, 26);
            this.TxtRequestNo.TabIndex = 0;
            this.TxtRequestNo.Tag = "";
            // 
            // TxtRequestDate
            // 
            this.TxtRequestDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRequestDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestDate.Location = new System.Drawing.Point(703, 58);
            this.TxtRequestDate.MaxLength = 100;
            this.TxtRequestDate.Name = "TxtRequestDate";
            this.TxtRequestDate.Size = new System.Drawing.Size(100, 26);
            this.TxtRequestDate.TabIndex = 2;
            this.TxtRequestDate.Tag = "S Request Date";
            this.TxtRequestDate.Enter += new System.EventHandler(this.TxtRequestDate_Enter);
            this.TxtRequestDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRequestDate_KeyPress);
            this.TxtRequestDate.Leave += new System.EventHandler(this.TxtRequestDate_Leave);
            // 
            // TxtDesignationCode
            // 
            this.TxtDesignationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDesignationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDesignationCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDesignationCode.Location = new System.Drawing.Point(165, 119);
            this.TxtDesignationCode.MaxLength = 50;
            this.TxtDesignationCode.Name = "TxtDesignationCode";
            this.TxtDesignationCode.ReadOnly = true;
            this.TxtDesignationCode.Size = new System.Drawing.Size(125, 26);
            this.TxtDesignationCode.TabIndex = 53;
            this.TxtDesignationCode.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblToDate);
            this.Edit.Controls.Add(this.LblFromDate);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSRequestNo);
            this.Edit.Controls.Add(this.TxtSRequestNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdPermissionForm);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1030, 477);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.Click += new System.EventHandler(this.Edit_Click);
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(339, 19);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 46;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP4
            // 
            this.DTP4.Location = new System.Drawing.Point(660, 20);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(20, 26);
            this.DTP4.TabIndex = 45;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(310, 17);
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
            this.TxtTo.Location = new System.Drawing.Point(581, 20);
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
            this.TxtFrom.Location = new System.Drawing.Point(231, 17);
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
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblToDate.Location = new System.Drawing.Point(546, 24);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(29, 18);
            this.LblToDate.TabIndex = 41;
            this.LblToDate.Text = "To :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFromDate.Location = new System.Drawing.Point(179, 20);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(47, 18);
            this.LblFromDate.TabIndex = 40;
            this.LblFromDate.Text = "From :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(363, 55);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSRequestNo
            // 
            this.LblSRequestNo.AutoSize = true;
            this.LblSRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSRequestNo.Location = new System.Drawing.Point(140, 56);
            this.LblSRequestNo.Name = "LblSRequestNo";
            this.LblSRequestNo.Size = new System.Drawing.Size(87, 18);
            this.LblSRequestNo.TabIndex = 37;
            this.LblSRequestNo.Text = "Request No :";
            // 
            // TxtSRequestNo
            // 
            this.TxtSRequestNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSRequestNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSRequestNo.Location = new System.Drawing.Point(231, 53);
            this.TxtSRequestNo.MaxLength = 50;
            this.TxtSRequestNo.Name = "TxtSRequestNo";
            this.TxtSRequestNo.Size = new System.Drawing.Size(125, 26);
            this.TxtSRequestNo.TabIndex = 36;
            this.TxtSRequestNo.Tag = "";
            this.TxtSRequestNo.TextChanged += new System.EventHandler(this.TxtSRequestNo_TextChanged);
            this.TxtSRequestNo.DoubleClick += new System.EventHandler(this.TxtSRequestNo_DoubleClick);
            this.TxtSRequestNo.Enter += new System.EventHandler(this.TxtSRequestNo_Enter);
            this.TxtSRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRequestNo_KeyDown);
            this.TxtSRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRequestNo_KeyPress);
            this.TxtSRequestNo.Leave += new System.EventHandler(this.TxtSRequestNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(719, 45);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdPermissionForm
            // 
            this.GrdPermissionForm.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdPermissionForm.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdPermissionForm.ColumnHeadersHeight = 40;
            this.GrdPermissionForm.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdPermissionForm.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.OTFormNo,
            this.RequestDate,
            this.From,
            this.TO,
            this.Column1,
            this.Column2,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdPermissionForm.GridColor = System.Drawing.Color.Black;
            this.GrdPermissionForm.Location = new System.Drawing.Point(17, 94);
            this.GrdPermissionForm.Name = "GrdPermissionForm";
            this.GrdPermissionForm.RowHeadersWidth = 70;
            this.GrdPermissionForm.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdPermissionForm.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdPermissionForm.Size = new System.Drawing.Size(997, 376);
            this.GrdPermissionForm.TabIndex = 0;
            this.GrdPermissionForm.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPermissionForm_CellContentClick);
            this.GrdPermissionForm.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdPermissionForm_RowsAdded);
            this.GrdPermissionForm.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdPermissionForm_RowsRemoved);
            // 
            // OTFormNo
            // 
            this.OTFormNo.DataPropertyName = "RequestNo";
            this.OTFormNo.HeaderText = "Request No";
            this.OTFormNo.Name = "OTFormNo";
            this.OTFormNo.ReadOnly = true;
            this.OTFormNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OTFormNo.Width = 120;
            // 
            // RequestDate
            // 
            this.RequestDate.DataPropertyName = "RequestDate";
            this.RequestDate.HeaderText = "Request Date";
            this.RequestDate.Name = "RequestDate";
            this.RequestDate.ReadOnly = true;
            this.RequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.RequestDate.Width = 125;
            // 
            // From
            // 
            this.From.DataPropertyName = "FromTime";
            this.From.HeaderText = "From";
            this.From.Name = "From";
            this.From.ReadOnly = true;
            this.From.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // TO
            // 
            this.TO.DataPropertyName = "ToTime";
            this.TO.HeaderText = "To";
            this.TO.Name = "TO";
            this.TO.ReadOnly = true;
            this.TO.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "EmployeeCode";
            this.Column1.HeaderText = "Employee Code";
            this.Column1.Name = "Column1";
            this.Column1.Width = 120;
            // 
            // Column2
            // 
            this.Column2.DataPropertyName = "EmployeeName";
            this.Column2.HeaderText = "Employee Name";
            this.Column2.Name = "Column2";
            this.Column2.Width = 180;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 80;
            // 
            // FrmPermissionRequestEmp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1040, 511);
            this.Controls.Add(this.TpPermissionForm);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPermissionRequestEmp";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Permission Request";
            this.Activated += new System.EventHandler(this.FrmPermissionRequestEmp_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPermissionRequestEmp_FormClosing);
            this.Load += new System.EventHandler(this.FrmPermissionRequestEmp_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPermissionRequestEmp_KeyPress);
            this.TpPermissionForm.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPermissionForm)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpPermissionForm;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TextBox TxtDesignation;
        private System.Windows.Forms.Label LblDesignation;
        private System.Windows.Forms.Label LblLastPermissionDate;
        private System.Windows.Forms.TextBox TxtLastPermissionDate;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.RichTextBox richTxtDescription;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.Label LblReason;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblRequestDate;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.TextBox TxtRequestDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSRequestNo;
        private System.Windows.Forms.TextBox TxtSRequestNo;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdPermissionForm;
        private System.Windows.Forms.TextBox TxtFromTime;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.TextBox TxtToTime;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtDesignationCode;
        private System.Windows.Forms.TextBox TxtTotHours;
        private System.Windows.Forms.Label LblTotHours;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.DataGridViewTextBoxColumn OTFormNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn RequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn From;
        private System.Windows.Forms.DataGridViewTextBoxColumn TO;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtEntryDAte;
    }
}