namespace SWOT_MFG
{
    partial class FrmLeaveSetting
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeaveSetting));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblMaxLeaves = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblLeaveType = new System.Windows.Forms.Label();
            this.CmbLeaveType = new System.Windows.Forms.ComboBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.CmbMaxLeaveType = new System.Windows.Forms.ComboBox();
            this.CmbPaidLeaveType = new System.Windows.Forms.ComboBox();
            this.LblPaidLeaves = new System.Windows.Forms.Label();
            this.CmbMinServiceType = new System.Windows.Forms.ComboBox();
            this.LblMinService = new System.Windows.Forms.Label();
            this.LblDescription = new System.Windows.Forms.Label();
            this.TxtDescription = new System.Windows.Forms.TextBox();
            this.numMaxLeaves = new System.Windows.Forms.NumericUpDown();
            this.numPaidLeaves = new System.Windows.Forms.NumericUpDown();
            this.numMinSevice = new System.Windows.Forms.NumericUpDown();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.chkLeave = new System.Windows.Forms.CheckBox();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbLeaveTaken = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Rbbeforeandafter = new System.Windows.Forms.RadioButton();
            this.Rbbeforeorafter = new System.Windows.Forms.RadioButton();
            this.txtShortName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CboLeaveCarry = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSLeaveType = new System.Windows.Forms.Label();
            this.CmbSLeaveType = new System.Windows.Forms.ComboBox();
            this.GrdLeaveSetting = new SWOT_MFG.DataGridViewEx();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.MaximumLeaves = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.PaidLeaves = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.MinimumSevice = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Edit = new System.Windows.Forms.DataGridViewImageColumn();
            this.Delete = new System.Windows.Forms.DataGridViewImageColumn();
            ((System.ComponentModel.ISupportInitialize)(this.numMaxLeaves)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.numPaidLeaves)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.numMinSevice)).BeginInit();
            this.GrpAdd.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveSetting)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(353, 179);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 9;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(754, 188);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 17;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(453, 179);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 10;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblMaxLeaves
            // 
            this.LblMaxLeaves.AutoSize = true;
            this.LblMaxLeaves.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMaxLeaves.Location = new System.Drawing.Point(585, 28);
            this.LblMaxLeaves.Name = "LblMaxLeaves";
            this.LblMaxLeaves.Size = new System.Drawing.Size(122, 18);
            this.LblMaxLeaves.TabIndex = 12;
            this.LblMaxLeaves.Text = "Maximum Leaves :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(342, 28);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 11;
            this.LblS1.Text = "*";
            // 
            // LblLeaveType
            // 
            this.LblLeaveType.AutoSize = true;
            this.LblLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLeaveType.Location = new System.Drawing.Point(91, 28);
            this.LblLeaveType.Name = "LblLeaveType";
            this.LblLeaveType.Size = new System.Drawing.Size(83, 18);
            this.LblLeaveType.TabIndex = 10;
            this.LblLeaveType.Text = "Leave Type :";
            // 
            // CmbLeaveType
            // 
            this.CmbLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbLeaveType.FormattingEnabled = true;
            this.CmbLeaveType.Items.AddRange(new object[] {
            "CASUAL LEAVE",
            "SICK LEAVE",
            "EARNED LEAVE",
            "MATERNITY LEAVE",
            "PATERNITY LEAVE",
            "OPTIONAL LEAVE",
            "COMPASSIONATE LEAVE",
            "MARRIAGE LEAVE",
            "LONG LEAVE",
            "SHORT LEAVE",
            "FUNERAL LEAVE",
            "EXAM LEAVE",
            ""});
            this.CmbLeaveType.Location = new System.Drawing.Point(184, 24);
            this.CmbLeaveType.Name = "CmbLeaveType";
            this.CmbLeaveType.Size = new System.Drawing.Size(152, 26);
            this.CmbLeaveType.TabIndex = 0;
            this.CmbLeaveType.Tag = "S Leave Type";
            this.CmbLeaveType.Validated += new System.EventHandler(this.CmbLeaveType_Validated);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(873, 30);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 13;
            this.LblS2.Text = "*";
            // 
            // CmbMaxLeaveType
            // 
            this.CmbMaxLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMaxLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMaxLeaveType.FormattingEnabled = true;
            this.CmbMaxLeaveType.Items.AddRange(new object[] {
            "Days",
            "Months"});
            this.CmbMaxLeaveType.Location = new System.Drawing.Point(781, 24);
            this.CmbMaxLeaveType.Name = "CmbMaxLeaveType";
            this.CmbMaxLeaveType.Size = new System.Drawing.Size(86, 26);
            this.CmbMaxLeaveType.TabIndex = 2;
            this.CmbMaxLeaveType.Tag = "S Maximum Leave Type";
            // 
            // CmbPaidLeaveType
            // 
            this.CmbPaidLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPaidLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbPaidLeaveType.FormattingEnabled = true;
            this.CmbPaidLeaveType.Items.AddRange(new object[] {
            "Days",
            "Months"});
            this.CmbPaidLeaveType.Location = new System.Drawing.Point(250, 62);
            this.CmbPaidLeaveType.Name = "CmbPaidLeaveType";
            this.CmbPaidLeaveType.Size = new System.Drawing.Size(86, 26);
            this.CmbPaidLeaveType.TabIndex = 4;
            this.CmbPaidLeaveType.Tag = "";
            // 
            // LblPaidLeaves
            // 
            this.LblPaidLeaves.AutoSize = true;
            this.LblPaidLeaves.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPaidLeaves.Location = new System.Drawing.Point(87, 65);
            this.LblPaidLeaves.Name = "LblPaidLeaves";
            this.LblPaidLeaves.Size = new System.Drawing.Size(87, 18);
            this.LblPaidLeaves.TabIndex = 14;
            this.LblPaidLeaves.Text = "Paid Leaves :";
            // 
            // CmbMinServiceType
            // 
            this.CmbMinServiceType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMinServiceType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMinServiceType.FormattingEnabled = true;
            this.CmbMinServiceType.Items.AddRange(new object[] {
            "Days",
            "Months"});
            this.CmbMinServiceType.Location = new System.Drawing.Point(781, 62);
            this.CmbMinServiceType.Name = "CmbMinServiceType";
            this.CmbMinServiceType.Size = new System.Drawing.Size(86, 26);
            this.CmbMinServiceType.TabIndex = 6;
            this.CmbMinServiceType.Tag = "";
            // 
            // LblMinService
            // 
            this.LblMinService.AutoSize = true;
            this.LblMinService.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMinService.Location = new System.Drawing.Point(584, 65);
            this.LblMinService.Name = "LblMinService";
            this.LblMinService.Size = new System.Drawing.Size(123, 18);
            this.LblMinService.TabIndex = 15;
            this.LblMinService.Text = "Minimum Service :";
            // 
            // LblDescription
            // 
            this.LblDescription.AutoSize = true;
            this.LblDescription.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDescription.Location = new System.Drawing.Point(87, 139);
            this.LblDescription.Name = "LblDescription";
            this.LblDescription.Size = new System.Drawing.Size(85, 18);
            this.LblDescription.TabIndex = 16;
            this.LblDescription.Text = "Description :";
            // 
            // TxtDescription
            // 
            this.TxtDescription.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDescription.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDescription.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDescription.Location = new System.Drawing.Point(184, 135);
            this.TxtDescription.MaxLength = 500;
            this.TxtDescription.Name = "TxtDescription";
            this.TxtDescription.Size = new System.Drawing.Size(381, 26);
            this.TxtDescription.TabIndex = 8;
            this.TxtDescription.Tag = "";
            // 
            // numMaxLeaves
            // 
            this.numMaxLeaves.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.numMaxLeaves.Location = new System.Drawing.Point(715, 25);
            this.numMaxLeaves.Name = "numMaxLeaves";
            this.numMaxLeaves.Size = new System.Drawing.Size(61, 26);
            this.numMaxLeaves.TabIndex = 1;
            this.numMaxLeaves.Tag = "N Maximum Leaves";
            this.numMaxLeaves.Validated += new System.EventHandler(this.numMaxLeaves_Validated);
            // 
            // numPaidLeaves
            // 
            this.numPaidLeaves.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.numPaidLeaves.Location = new System.Drawing.Point(184, 62);
            this.numPaidLeaves.Name = "numPaidLeaves";
            this.numPaidLeaves.Size = new System.Drawing.Size(61, 26);
            this.numPaidLeaves.TabIndex = 3;
            this.numPaidLeaves.Tag = "";
            this.numPaidLeaves.Validated += new System.EventHandler(this.numPaidLeaves_Validated);
            // 
            // numMinSevice
            // 
            this.numMinSevice.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.numMinSevice.Location = new System.Drawing.Point(715, 62);
            this.numMinSevice.Name = "numMinSevice";
            this.numMinSevice.Size = new System.Drawing.Size(61, 26);
            this.numMinSevice.TabIndex = 5;
            this.numMinSevice.Tag = "";
            this.numMinSevice.Validated += new System.EventHandler(this.numMinSevice_Validated);
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.chkLeave);
            this.GrpAdd.Controls.Add(this.label5);
            this.GrpAdd.Controls.Add(this.CmbLeaveTaken);
            this.GrpAdd.Controls.Add(this.label4);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.groupBox1);
            this.GrpAdd.Controls.Add(this.txtShortName);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.CboLeaveCarry);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.numMinSevice);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.numPaidLeaves);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.numMaxLeaves);
            this.GrpAdd.Controls.Add(this.LblMaxLeaves);
            this.GrpAdd.Controls.Add(this.TxtDescription);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblDescription);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.CmbMinServiceType);
            this.GrpAdd.Controls.Add(this.LblLeaveType);
            this.GrpAdd.Controls.Add(this.CmbLeaveType);
            this.GrpAdd.Controls.Add(this.LblMinService);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.CmbPaidLeaveType);
            this.GrpAdd.Controls.Add(this.CmbMaxLeaveType);
            this.GrpAdd.Controls.Add(this.LblPaidLeaves);
            this.GrpAdd.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(12, 1);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Size = new System.Drawing.Size(902, 223);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // chkLeave
            // 
            this.chkLeave.AutoSize = true;
            this.chkLeave.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkLeave.Location = new System.Drawing.Point(586, 163);
            this.chkLeave.Name = "chkLeave";
            this.chkLeave.Size = new System.Drawing.Size(133, 19);
            this.chkLeave.TabIndex = 360;
            this.chkLeave.Text = "Leave EnCashment";
            this.chkLeave.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.chkLeave.UseVisualStyleBackColor = true;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(830, 134);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(15, 18);
            this.label5.TabIndex = 26;
            this.label5.Text = "*";
            // 
            // CmbLeaveTaken
            // 
            this.CmbLeaveTaken.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbLeaveTaken.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbLeaveTaken.FormattingEnabled = true;
            this.CmbLeaveTaken.Items.AddRange(new object[] {
            "Monthly",
            "Yearly"});
            this.CmbLeaveTaken.Location = new System.Drawing.Point(714, 131);
            this.CmbLeaveTaken.Name = "CmbLeaveTaken";
            this.CmbLeaveTaken.Size = new System.Drawing.Size(110, 26);
            this.CmbLeaveTaken.TabIndex = 24;
            this.CmbLeaveTaken.Tag = "S Leave Taken";
            this.CmbLeaveTaken.Validated += new System.EventHandler(this.CmbLeaveTaken_Validated);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(617, 134);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(90, 18);
            this.label4.TabIndex = 25;
            this.label4.Text = "Leave Taken :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(873, 100);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(15, 18);
            this.label3.TabIndex = 23;
            this.label3.Text = "*";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.Rbbeforeandafter);
            this.groupBox1.Controls.Add(this.Rbbeforeorafter);
            this.groupBox1.Location = new System.Drawing.Point(361, 11);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(204, 103);
            this.groupBox1.TabIndex = 22;
            this.groupBox1.TabStop = false;
            // 
            // Rbbeforeandafter
            // 
            this.Rbbeforeandafter.AutoSize = true;
            this.Rbbeforeandafter.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Rbbeforeandafter.Location = new System.Drawing.Point(32, 66);
            this.Rbbeforeandafter.Name = "Rbbeforeandafter";
            this.Rbbeforeandafter.Size = new System.Drawing.Size(130, 22);
            this.Rbbeforeandafter.TabIndex = 2;
            this.Rbbeforeandafter.TabStop = true;
            this.Rbbeforeandafter.Text = "Before And After";
            this.Rbbeforeandafter.UseVisualStyleBackColor = true;
            // 
            // Rbbeforeorafter
            // 
            this.Rbbeforeorafter.AutoSize = true;
            this.Rbbeforeorafter.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Rbbeforeorafter.Location = new System.Drawing.Point(32, 29);
            this.Rbbeforeorafter.Name = "Rbbeforeorafter";
            this.Rbbeforeorafter.Size = new System.Drawing.Size(120, 22);
            this.Rbbeforeorafter.TabIndex = 0;
            this.Rbbeforeorafter.TabStop = true;
            this.Rbbeforeorafter.Text = "Before Or After";
            this.Rbbeforeorafter.UseVisualStyleBackColor = true;
            // 
            // txtShortName
            // 
            this.txtShortName.BackColor = System.Drawing.SystemColors.Window;
            this.txtShortName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtShortName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtShortName.Location = new System.Drawing.Point(714, 96);
            this.txtShortName.MaxLength = 2;
            this.txtShortName.Name = "txtShortName";
            this.txtShortName.Size = new System.Drawing.Size(155, 26);
            this.txtShortName.TabIndex = 21;
            this.txtShortName.Tag = "S Short Name";
            this.txtShortName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtShortName_KeyPress);
            this.txtShortName.Validated += new System.EventHandler(this.txtShortName_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(619, 99);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(88, 18);
            this.label2.TabIndex = 20;
            this.label2.Text = "Short Name :";
            // 
            // CboLeaveCarry
            // 
            this.CboLeaveCarry.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CboLeaveCarry.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CboLeaveCarry.FormattingEnabled = true;
            this.CboLeaveCarry.Items.AddRange(new object[] {
            "Yes",
            "No"});
            this.CboLeaveCarry.Location = new System.Drawing.Point(184, 101);
            this.CboLeaveCarry.Name = "CboLeaveCarry";
            this.CboLeaveCarry.Size = new System.Drawing.Size(86, 26);
            this.CboLeaveCarry.TabIndex = 7;
            this.CboLeaveCarry.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(33, 104);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(140, 18);
            this.label1.TabIndex = 18;
            this.label1.Text = "Leave Carry Forward :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblSLeaveType);
            this.GrpEdit.Controls.Add(this.CmbSLeaveType);
            this.GrpEdit.Controls.Add(this.GrdLeaveSetting);
            this.GrpEdit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(12, 230);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Size = new System.Drawing.Size(902, 289);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(764, 25);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSLeaveType
            // 
            this.LblSLeaveType.AutoSize = true;
            this.LblSLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSLeaveType.Location = new System.Drawing.Point(91, 34);
            this.LblSLeaveType.Name = "LblSLeaveType";
            this.LblSLeaveType.Size = new System.Drawing.Size(83, 18);
            this.LblSLeaveType.TabIndex = 3;
            this.LblSLeaveType.Text = "Leave Type :";
            // 
            // CmbSLeaveType
            // 
            this.CmbSLeaveType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSLeaveType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSLeaveType.FormattingEnabled = true;
            this.CmbSLeaveType.Items.AddRange(new object[] {
            "Annual Leave",
            "Medical Leave",
            "Maternity Leave",
            "Paternity Leave",
            "Marriage Leave",
            "Compassionate Leave",
            "Optional Leave"});
            this.CmbSLeaveType.Location = new System.Drawing.Point(184, 30);
            this.CmbSLeaveType.Name = "CmbSLeaveType";
            this.CmbSLeaveType.Size = new System.Drawing.Size(152, 26);
            this.CmbSLeaveType.TabIndex = 0;
            this.CmbSLeaveType.Tag = "";
            this.CmbSLeaveType.SelectedIndexChanged += new System.EventHandler(this.CmbSLeaveType_SelectedIndexChanged);
            // 
            // GrdLeaveSetting
            // 
            this.GrdLeaveSetting.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLeaveSetting.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLeaveSetting.ColumnHeadersHeight = 40;
            this.GrdLeaveSetting.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLeaveSetting.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LeaveType,
            this.MaximumLeaves,
            this.PaidLeaves,
            this.MinimumSevice,
            this.Edit,
            this.Delete});
            this.GrdLeaveSetting.GridColor = System.Drawing.Color.Black;
            this.GrdLeaveSetting.Location = new System.Drawing.Point(37, 65);
            this.GrdLeaveSetting.Name = "GrdLeaveSetting";
            this.GrdLeaveSetting.RowHeadersWidth = 55;
            this.GrdLeaveSetting.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLeaveSetting.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdLeaveSetting.Size = new System.Drawing.Size(823, 220);
            this.GrdLeaveSetting.TabIndex = 2;
            this.GrdLeaveSetting.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLeaveSetting_CellContentClick);
            this.GrdLeaveSetting.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLeaveSetting_RowsAdded);
            this.GrdLeaveSetting.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLeaveSetting_RowsRemoved);
            // 
            // LeaveType
            // 
            this.LeaveType.DataPropertyName = "LeaveType";
            this.LeaveType.HeaderText = "Leave Type";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 160;
            // 
            // MaximumLeaves
            // 
            this.MaximumLeaves.DataPropertyName = "MaximumLeaves";
            this.MaximumLeaves.HeaderText = "Maximum Leaves";
            this.MaximumLeaves.Name = "MaximumLeaves";
            this.MaximumLeaves.ReadOnly = true;
            this.MaximumLeaves.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.MaximumLeaves.Width = 140;
            // 
            // PaidLeaves
            // 
            this.PaidLeaves.DataPropertyName = "PaidLeaves";
            this.PaidLeaves.HeaderText = "Paid Leaves";
            this.PaidLeaves.Name = "PaidLeaves";
            this.PaidLeaves.ReadOnly = true;
            this.PaidLeaves.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.PaidLeaves.Width = 140;
            // 
            // MinimumSevice
            // 
            this.MinimumSevice.DataPropertyName = "MinimumService";
            this.MinimumSevice.HeaderText = "Minimum Service";
            this.MinimumSevice.Name = "MinimumSevice";
            this.MinimumSevice.ReadOnly = true;
            this.MinimumSevice.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.MinimumSevice.Width = 140;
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
            // FrmLeaveSetting
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(926, 524);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLeaveSetting";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Leave Setting";
            this.Activated += new System.EventHandler(this.FrmLeaveSetting_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLeaveSetting_FormClosing);
            this.Load += new System.EventHandler(this.FrmLeaveSetting_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLeaveSetting_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.numMaxLeaves)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.numPaidLeaves)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.numMinSevice)).EndInit();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLeaveSetting)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMaxLeaves;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblLeaveType;
        private System.Windows.Forms.ComboBox CmbLeaveType;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.ComboBox CmbMaxLeaveType;
        private System.Windows.Forms.ComboBox CmbPaidLeaveType;
        private System.Windows.Forms.Label LblPaidLeaves;
        private System.Windows.Forms.ComboBox CmbMinServiceType;
        private System.Windows.Forms.Label LblMinService;
        private System.Windows.Forms.Label LblDescription;
        private System.Windows.Forms.TextBox TxtDescription;
        private System.Windows.Forms.NumericUpDown numMaxLeaves;
        private System.Windows.Forms.NumericUpDown numPaidLeaves;
        private System.Windows.Forms.NumericUpDown numMinSevice;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private DataGridViewEx GrdLeaveSetting;
        private System.Windows.Forms.Label LblSLeaveType;
        private System.Windows.Forms.ComboBox CmbSLeaveType;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.ComboBox CboLeaveCarry;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtShortName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.RadioButton Rbbeforeandafter;
        private System.Windows.Forms.RadioButton Rbbeforeorafter;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox CmbLeaveTaken;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckBox chkLeave;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn MaximumLeaves;
        private System.Windows.Forms.DataGridViewTextBoxColumn PaidLeaves;
        private System.Windows.Forms.DataGridViewTextBoxColumn MinimumSevice;
        private System.Windows.Forms.DataGridViewImageColumn Edit;
        private System.Windows.Forms.DataGridViewImageColumn Delete;

    }
}