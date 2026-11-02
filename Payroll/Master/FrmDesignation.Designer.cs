namespace SWOT_MFG
{
    partial class FrmDesignation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDesignation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LBL3 = new System.Windows.Forms.Label();
            this.CmbDepartment = new System.Windows.Forms.ComboBox();
            this.txtDepartmentcode = new System.Windows.Forms.TextBox();
            this.lblDepartment = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblDesignationCode = new System.Windows.Forms.Label();
            this.LblDesignationName = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtDesignationCode = new System.Windows.Forms.TextBox();
            this.TxtDesignationName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.CmbSDepartmentName = new System.Windows.Forms.ComboBox();
            this.lblDepartName = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDesignationCode = new System.Windows.Forms.Label();
            this.TxtSDesignationCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.ChkEligible = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtInsAmt = new System.Windows.Forms.TextBox();
            this.CmbAmtWages = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtMobEliAmt = new System.Windows.Forms.TextBox();
            this.lblGrade = new System.Windows.Forms.Label();
            this.CmbGrade = new System.Windows.Forms.ComboBox();
            this.txtGradeCode = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdDesignation = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Grade = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDesignation)).BeginInit();
            this.SuspendLayout();
            // 
            // LBL3
            // 
            this.LBL3.AutoSize = true;
            this.LBL3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LBL3.ForeColor = System.Drawing.Color.Blue;
            this.LBL3.Location = new System.Drawing.Point(332, 20);
            this.LBL3.Name = "LBL3";
            this.LBL3.Size = new System.Drawing.Size(12, 15);
            this.LBL3.TabIndex = 12;
            this.LBL3.Text = "*";
            // 
            // CmbDepartment
            // 
            this.CmbDepartment.BackColor = System.Drawing.Color.White;
            this.CmbDepartment.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDepartment.FormattingEnabled = true;
            this.CmbDepartment.Location = new System.Drawing.Point(219, 16);
            this.CmbDepartment.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbDepartment.Name = "CmbDepartment";
            this.CmbDepartment.Size = new System.Drawing.Size(110, 23);
            this.CmbDepartment.Sorted = true;
            this.CmbDepartment.TabIndex = 0;
            this.CmbDepartment.Tag = "S Department Name";
            this.CmbDepartment.SelectedIndexChanged += new System.EventHandler(this.cmbDepartment_SelectedIndexChanged);
            this.CmbDepartment.Enter += new System.EventHandler(this.cmbDepartment_Enter);
            // 
            // txtDepartmentcode
            // 
            this.txtDepartmentcode.BackColor = System.Drawing.SystemColors.Window;
            this.txtDepartmentcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtDepartmentcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDepartmentcode.Location = new System.Drawing.Point(219, 17);
            this.txtDepartmentcode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtDepartmentcode.MaxLength = 50;
            this.txtDepartmentcode.Name = "txtDepartmentcode";
            this.txtDepartmentcode.Size = new System.Drawing.Size(110, 21);
            this.txtDepartmentcode.TabIndex = 10;
            this.txtDepartmentcode.Tag = "";
            this.txtDepartmentcode.Visible = false;
            // 
            // lblDepartment
            // 
            this.lblDepartment.AutoSize = true;
            this.lblDepartment.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblDepartment.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblDepartment.Location = new System.Drawing.Point(138, 20);
            this.lblDepartment.Name = "lblDepartment";
            this.lblDepartment.Size = new System.Drawing.Size(78, 15);
            this.lblDepartment.TabIndex = 9;
            this.lblDepartment.Text = "Department :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(628, 119);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(719, 40);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblDesignationCode
            // 
            this.LblDesignationCode.AutoSize = true;
            this.LblDesignationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDesignationCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDesignationCode.Location = new System.Drawing.Point(105, 45);
            this.LblDesignationCode.Name = "LblDesignationCode";
            this.LblDesignationCode.Size = new System.Drawing.Size(111, 15);
            this.LblDesignationCode.TabIndex = 4;
            this.LblDesignationCode.Text = "Designation Code :";
            // 
            // LblDesignationName
            // 
            this.LblDesignationName.AutoSize = true;
            this.LblDesignationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDesignationName.Location = new System.Drawing.Point(422, 43);
            this.LblDesignationName.Name = "LblDesignationName";
            this.LblDesignationName.Size = new System.Drawing.Size(116, 15);
            this.LblDesignationName.TabIndex = 6;
            this.LblDesignationName.Text = "Designation Name :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(418, 123);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(319, 123);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtDesignationCode
            // 
            this.TxtDesignationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDesignationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDesignationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDesignationCode.Location = new System.Drawing.Point(219, 41);
            this.TxtDesignationCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDesignationCode.MaxLength = 50;
            this.TxtDesignationCode.Name = "TxtDesignationCode";
            this.TxtDesignationCode.ReadOnly = true;
            this.TxtDesignationCode.Size = new System.Drawing.Size(110, 21);
            this.TxtDesignationCode.TabIndex = 1;
            this.TxtDesignationCode.Tag = "S Designation Code";
            this.TxtDesignationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDesignationCode_KeyDown);
            this.TxtDesignationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDesignationCode_KeyPress);
            this.TxtDesignationCode.Validated += new System.EventHandler(this.TxtDesignationCode_Validated);
            // 
            // TxtDesignationName
            // 
            this.TxtDesignationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDesignationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDesignationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDesignationName.Location = new System.Drawing.Point(541, 39);
            this.TxtDesignationName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDesignationName.MaxLength = 100;
            this.TxtDesignationName.Name = "TxtDesignationName";
            this.TxtDesignationName.Size = new System.Drawing.Size(176, 21);
            this.TxtDesignationName.TabIndex = 2;
            this.TxtDesignationName.Tag = "S Designation Name";
            this.TxtDesignationName.Validated += new System.EventHandler(this.TxtDesignationName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(332, 45);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // CmbSDepartmentName
            // 
            this.CmbSDepartmentName.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSDepartmentName.FormattingEnabled = true;
            this.CmbSDepartmentName.Location = new System.Drawing.Point(501, 28);
            this.CmbSDepartmentName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbSDepartmentName.Name = "CmbSDepartmentName";
            this.CmbSDepartmentName.Size = new System.Drawing.Size(106, 23);
            this.CmbSDepartmentName.TabIndex = 7;
            this.CmbSDepartmentName.SelectedIndexChanged += new System.EventHandler(this.ComboDepartmentName_SelectedIndexChanged);
            this.CmbSDepartmentName.Enter += new System.EventHandler(this.ComboDepartmentName_Enter);
            // 
            // lblDepartName
            // 
            this.lblDepartName.AutoSize = true;
            this.lblDepartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblDepartName.Location = new System.Drawing.Point(381, 32);
            this.lblDepartName.Name = "lblDepartName";
            this.lblDepartName.Size = new System.Drawing.Size(115, 15);
            this.lblDepartName.TabIndex = 6;
            this.lblDepartName.Text = "Department Name :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(612, 21);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSDesignationCode
            // 
            this.LblSDesignationCode.AutoSize = true;
            this.LblSDesignationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDesignationCode.Location = new System.Drawing.Point(51, 32);
            this.LblSDesignationCode.Name = "LblSDesignationCode";
            this.LblSDesignationCode.Size = new System.Drawing.Size(111, 15);
            this.LblSDesignationCode.TabIndex = 3;
            this.LblSDesignationCode.Text = "Designation Code :";
            // 
            // TxtSDesignationCode
            // 
            this.TxtSDesignationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSDesignationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDesignationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSDesignationCode.Location = new System.Drawing.Point(163, 30);
            this.TxtSDesignationCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSDesignationCode.MaxLength = 50;
            this.TxtSDesignationCode.Name = "TxtSDesignationCode";
            this.TxtSDesignationCode.Size = new System.Drawing.Size(109, 21);
            this.TxtSDesignationCode.TabIndex = 0;
            this.TxtSDesignationCode.Tag = "";
            this.TxtSDesignationCode.TextChanged += new System.EventHandler(this.TxtSDesignationCode_TextChanged);
            this.TxtSDesignationCode.DoubleClick += new System.EventHandler(this.TxtSDesignationCode_DoubleClick);
            this.TxtSDesignationCode.Enter += new System.EventHandler(this.TxtSDesignationCode_Enter);
            this.TxtSDesignationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSDesignationCode_KeyDown);
            this.TxtSDesignationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDesignationCode_KeyPress);
            this.TxtSDesignationCode.Leave += new System.EventHandler(this.TxtSDesignationCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(275, 33);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.ChkEligible);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.TxtInsAmt);
            this.GrpAdd.Controls.Add(this.CmbAmtWages);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtMobEliAmt);
            this.GrpAdd.Controls.Add(this.lblGrade);
            this.GrpAdd.Controls.Add(this.CmbGrade);
            this.GrpAdd.Controls.Add(this.txtGradeCode);
            this.GrpAdd.Controls.Add(this.lblDepartment);
            this.GrpAdd.Controls.Add(this.LblDesignationName);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LBL3);
            this.GrpAdd.Controls.Add(this.LblDesignationCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.CmbDepartment);
            this.GrpAdd.Controls.Add(this.TxtDesignationCode);
            this.GrpAdd.Controls.Add(this.TxtDesignationName);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.txtDepartmentcode);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 3);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(784, 163);
            this.GrpAdd.TabIndex = 13;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // ChkEligible
            // 
            this.ChkEligible.AutoSize = true;
            this.ChkEligible.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkEligible.Location = new System.Drawing.Point(120, 96);
            this.ChkEligible.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.ChkEligible.Name = "ChkEligible";
            this.ChkEligible.Size = new System.Drawing.Size(108, 19);
            this.ChkEligible.TabIndex = 24;
            this.ChkEligible.Text = "Mobile Eligible";
            this.ChkEligible.UseVisualStyleBackColor = true;
            this.ChkEligible.CheckedChanged += new System.EventHandler(this.ChkEligible_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(403, 93);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(135, 15);
            this.label3.TabIndex = 23;
            this.label3.Text = "Insurance Amount(Rs) :";
            // 
            // TxtInsAmt
            // 
            this.TxtInsAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtInsAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInsAmt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInsAmt.Location = new System.Drawing.Point(541, 91);
            this.TxtInsAmt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtInsAmt.MaxLength = 50;
            this.TxtInsAmt.Name = "TxtInsAmt";
            this.TxtInsAmt.Size = new System.Drawing.Size(110, 21);
            this.TxtInsAmt.TabIndex = 22;
            this.TxtInsAmt.Tag = "";
            this.TxtInsAmt.Text = "0.00";
            this.TxtInsAmt.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtInsAmt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInsAmt_KeyPress);
            // 
            // CmbAmtWages
            // 
            this.CmbAmtWages.BackColor = System.Drawing.Color.White;
            this.CmbAmtWages.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbAmtWages.FormattingEnabled = true;
            this.CmbAmtWages.Items.AddRange(new object[] {
            "No",
            "Yes"});
            this.CmbAmtWages.Location = new System.Drawing.Point(541, 64);
            this.CmbAmtWages.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbAmtWages.Name = "CmbAmtWages";
            this.CmbAmtWages.Size = new System.Drawing.Size(110, 23);
            this.CmbAmtWages.Sorted = true;
            this.CmbAmtWages.TabIndex = 21;
            this.CmbAmtWages.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(423, 68);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(115, 15);
            this.label1.TabIndex = 20;
            this.label1.Text = "Attendance Wages :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(51, 70);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(165, 15);
            this.label2.TabIndex = 18;
            this.label2.Text = "Mobile Eligible Amount(RS) :";
            // 
            // TxtMobEliAmt
            // 
            this.TxtMobEliAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMobEliAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMobEliAmt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMobEliAmt.Location = new System.Drawing.Point(219, 66);
            this.TxtMobEliAmt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMobEliAmt.MaxLength = 50;
            this.TxtMobEliAmt.Name = "TxtMobEliAmt";
            this.TxtMobEliAmt.Size = new System.Drawing.Size(110, 21);
            this.TxtMobEliAmt.TabIndex = 16;
            this.TxtMobEliAmt.Tag = "";
            this.TxtMobEliAmt.Text = "0.00";
            this.TxtMobEliAmt.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtMobEliAmt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMobEliAmt_KeyPress);
            // 
            // lblGrade
            // 
            this.lblGrade.AutoSize = true;
            this.lblGrade.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblGrade.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblGrade.Location = new System.Drawing.Point(491, 16);
            this.lblGrade.Name = "lblGrade";
            this.lblGrade.Size = new System.Drawing.Size(47, 15);
            this.lblGrade.TabIndex = 15;
            this.lblGrade.Text = "Grade :";
            // 
            // CmbGrade
            // 
            this.CmbGrade.BackColor = System.Drawing.Color.White;
            this.CmbGrade.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbGrade.FormattingEnabled = true;
            this.CmbGrade.Location = new System.Drawing.Point(541, 14);
            this.CmbGrade.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbGrade.Name = "CmbGrade";
            this.CmbGrade.Size = new System.Drawing.Size(110, 23);
            this.CmbGrade.Sorted = true;
            this.CmbGrade.TabIndex = 13;
            this.CmbGrade.Tag = "";
            this.CmbGrade.SelectedIndexChanged += new System.EventHandler(this.CmbGrade_SelectedIndexChanged);
            this.CmbGrade.Enter += new System.EventHandler(this.CmbGrade_Enter);
            this.CmbGrade.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbGrade_KeyDown);
            this.CmbGrade.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbGrade_KeyPress);
            // 
            // txtGradeCode
            // 
            this.txtGradeCode.BackColor = System.Drawing.SystemColors.Window;
            this.txtGradeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtGradeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGradeCode.Location = new System.Drawing.Point(541, 14);
            this.txtGradeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtGradeCode.MaxLength = 50;
            this.txtGradeCode.Name = "txtGradeCode";
            this.txtGradeCode.Size = new System.Drawing.Size(110, 21);
            this.txtGradeCode.TabIndex = 14;
            this.txtGradeCode.Tag = "";
            this.txtGradeCode.Visible = false;
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSDesignationCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.CmbSDepartmentName);
            this.GrpEdit.Controls.Add(this.TxtSDesignationCode);
            this.GrpEdit.Controls.Add(this.lblDepartName);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdDesignation);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 164);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(784, 327);
            this.GrpEdit.TabIndex = 14;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdDesignation
            // 
            this.GrdDesignation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDesignation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdDesignation.ColumnHeadersHeight = 40;
            this.GrdDesignation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdDesignation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.DesignationCode,
            this.DesignationName,
            this.Grade,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdDesignation.GridColor = System.Drawing.Color.Black;
            this.GrdDesignation.Location = new System.Drawing.Point(43, 59);
            this.GrdDesignation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdDesignation.Name = "GrdDesignation";
            this.GrdDesignation.RowHeadersWidth = 50;
            this.GrdDesignation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdDesignation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdDesignation.Size = new System.Drawing.Size(713, 252);
            this.GrdDesignation.TabIndex = 1;
            this.GrdDesignation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDesignation_CellContentClick);
            this.GrdDesignation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdDesignation_RowsAdded);
            this.GrdDesignation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdDesignation_RowsRemoved);
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "DepartmentName";
            this.Column1.HeaderText = "Department Name";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 140;
            // 
            // DesignationCode
            // 
            this.DesignationCode.DataPropertyName = "DesignationCode";
            this.DesignationCode.HeaderText = "Designation Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationCode.Width = 80;
            // 
            // DesignationName
            // 
            this.DesignationName.DataPropertyName = "DesignationName";
            this.DesignationName.HeaderText = "Designation Name";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationName.Width = 160;
            // 
            // Grade
            // 
            this.Grade.DataPropertyName = "GradeName";
            this.Grade.HeaderText = "Grade Name";
            this.Grade.Name = "Grade";
            this.Grade.ReadOnly = true;
            this.Grade.Width = 110;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // FrmDesignation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(793, 499);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDesignation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Designation Master";
            this.Activated += new System.EventHandler(this.FrmDesignation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDesignation_FormClosing);
            this.Load += new System.EventHandler(this.FrmDesignation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDesignation_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDesignation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDesignationCode;
        private System.Windows.Forms.TextBox TxtDesignationCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDesignationName;
        private System.Windows.Forms.TextBox TxtDesignationName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSDesignationCode;
        private System.Windows.Forms.TextBox TxtSDesignationCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdDesignation;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.ComboBox CmbDepartment;
        private System.Windows.Forms.TextBox txtDepartmentcode;
        private System.Windows.Forms.Label lblDepartment;
        private System.Windows.Forms.Label LBL3;
        private System.Windows.Forms.Label lblDepartName;
        private System.Windows.Forms.ComboBox CmbSDepartmentName;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label lblGrade;
        private System.Windows.Forms.ComboBox CmbGrade;
        private System.Windows.Forms.TextBox txtGradeCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtMobEliAmt;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtInsAmt;
        private System.Windows.Forms.ComboBox CmbAmtWages;
        private System.Windows.Forms.CheckBox ChkEligible;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Grade;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}