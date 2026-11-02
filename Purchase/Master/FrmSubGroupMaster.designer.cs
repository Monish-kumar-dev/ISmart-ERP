namespace SWOT_MFG
{
    partial class FrmSubGroupMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSubGroupMaster));
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblDepartmentCode = new System.Windows.Forms.Label();
            this.LblDepartmentName = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtGrpCode = new System.Windows.Forms.TextBox();
            this.TxtGrpName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSSubGroupName = new System.Windows.Forms.TextBox();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.chkBankSt = new System.Windows.Forms.CheckBox();
            this.TxtMainGroupName = new System.Windows.Forms.TextBox();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblMainGroupName = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtMainGroupCode = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.button2 = new System.Windows.Forms.Button();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.c1FlexGrid1Earn = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtSSubGroup = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1Earn)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(508, 126);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(170, 75);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblDepartmentCode
            // 
            this.LblDepartmentCode.AutoSize = true;
            this.LblDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDepartmentCode.Location = new System.Drawing.Point(65, 44);
            this.LblDepartmentCode.Name = "LblDepartmentCode";
            this.LblDepartmentCode.Size = new System.Drawing.Size(104, 15);
            this.LblDepartmentCode.TabIndex = 4;
            this.LblDepartmentCode.Text = "Sub Group Code :";
            // 
            // LblDepartmentName
            // 
            this.LblDepartmentName.AutoSize = true;
            this.LblDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentName.Location = new System.Drawing.Point(60, 73);
            this.LblDepartmentName.Name = "LblDepartmentName";
            this.LblDepartmentName.Size = new System.Drawing.Size(109, 15);
            this.LblDepartmentName.TabIndex = 6;
            this.LblDepartmentName.Text = "Sub Group Name :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(329, 107);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 6;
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
            this.BtnSubmit.Location = new System.Drawing.Point(251, 107);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtGrpCode
            // 
            this.TxtGrpCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGrpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGrpCode.Location = new System.Drawing.Point(183, 43);
            this.TxtGrpCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGrpCode.MaxLength = 3;
            this.TxtGrpCode.Name = "TxtGrpCode";
            this.TxtGrpCode.Size = new System.Drawing.Size(130, 21);
            this.TxtGrpCode.TabIndex = 2;
            this.TxtGrpCode.Tag = "S Sub Group Code";
            this.TxtGrpCode.Click += new System.EventHandler(this.TxtGrpCode_Click);
            this.TxtGrpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrpCode_KeyDown);
            this.TxtGrpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrpCode_KeyPress);
            this.TxtGrpCode.Validated += new System.EventHandler(this.TxtGrpCode_Validated);
            // 
            // TxtGrpName
            // 
            this.TxtGrpName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGrpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGrpName.Location = new System.Drawing.Point(183, 71);
            this.TxtGrpName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGrpName.MaxLength = 75;
            this.TxtGrpName.Name = "TxtGrpName";
            this.TxtGrpName.Size = new System.Drawing.Size(200, 21);
            this.TxtGrpName.TabIndex = 3;
            this.TxtGrpName.Tag = "S Sub Group Name";
            this.TxtGrpName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrpName_KeyPress);
            this.TxtGrpName.Validated += new System.EventHandler(this.TxtGrpName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(170, 47);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(516, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 11;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSSubGroupName
            // 
            this.TxtSSubGroupName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSubGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSubGroupName.Location = new System.Drawing.Point(120, 18);
            this.TxtSSubGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSubGroupName.MaxLength = 50;
            this.TxtSSubGroupName.Name = "TxtSSubGroupName";
            this.TxtSSubGroupName.Size = new System.Drawing.Size(131, 21);
            this.TxtSSubGroupName.TabIndex = 8;
            this.TxtSSubGroupName.TextChanged += new System.EventHandler(this.TxtSSubGroupName_TextChanged);
            this.TxtSSubGroupName.DoubleClick += new System.EventHandler(this.TxtSSubGroupName_DoubleClick);
            this.TxtSSubGroupName.Enter += new System.EventHandler(this.TxtSSubGroupName_Enter);
            this.TxtSSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSubGroupName_KeyDown);
            this.TxtSSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSubGroupName_KeyPress);
            this.TxtSSubGroupName.Leave += new System.EventHandler(this.TxtSSubGroupName_Leave);
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.chkBankSt);
            this.GrpAdd.Controls.Add(this.TxtMainGroupName);
            this.GrpAdd.Controls.Add(this.LblHelp1);
            this.GrpAdd.Controls.Add(this.LblMainGroupName);
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.TxtMainGroupCode);
            this.GrpAdd.Controls.Add(this.LblDepartmentCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtGrpName);
            this.GrpAdd.Controls.Add(this.TxtGrpCode);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblDepartmentName);
            this.GrpAdd.Location = new System.Drawing.Point(5, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(688, 152);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            this.GrpAdd.Enter += new System.EventHandler(this.GrpAdd_Enter);
            // 
            // chkBankSt
            // 
            this.chkBankSt.AutoSize = true;
            this.chkBankSt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkBankSt.Location = new System.Drawing.Point(430, 41);
            this.chkBankSt.Name = "chkBankSt";
            this.chkBankSt.Size = new System.Drawing.Size(173, 19);
            this.chkBankSt.TabIndex = 4;
            this.chkBankSt.Text = "Bank Statement Applicable";
            this.chkBankSt.UseVisualStyleBackColor = true;
            // 
            // TxtMainGroupName
            // 
            this.TxtMainGroupName.BackColor = System.Drawing.Color.LightGray;
            this.TxtMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupName.Enabled = false;
            this.TxtMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGroupName.Location = new System.Drawing.Point(241, 13);
            this.TxtMainGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMainGroupName.MaxLength = 50;
            this.TxtMainGroupName.Name = "TxtMainGroupName";
            this.TxtMainGroupName.ReadOnly = true;
            this.TxtMainGroupName.Size = new System.Drawing.Size(142, 21);
            this.TxtMainGroupName.TabIndex = 1;
            this.TxtMainGroupName.Tag = "S Main Group Code";
            this.TxtMainGroupName.TextChanged += new System.EventHandler(this.TxtMainGroupName_TextChanged);
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(395, 16);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(58, 15);
            this.LblHelp1.TabIndex = 12;
            this.LblHelp1.Text = "Press F1 ";
            this.LblHelp1.Visible = false;
            // 
            // LblMainGroupName
            // 
            this.LblMainGroupName.AutoSize = true;
            this.LblMainGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainGroupName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMainGroupName.Location = new System.Drawing.Point(54, 16);
            this.LblMainGroupName.Name = "LblMainGroupName";
            this.LblMainGroupName.Size = new System.Drawing.Size(115, 15);
            this.LblMainGroupName.TabIndex = 10;
            this.LblMainGroupName.Text = "Main Group Name :";
            // 
            // label3
            // 
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(170, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(10, 11);
            this.label3.TabIndex = 11;
            this.label3.Text = "*";
            // 
            // TxtMainGroupCode
            // 
            this.TxtMainGroupCode.BackColor = System.Drawing.Color.White;
            this.TxtMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainGroupCode.Location = new System.Drawing.Point(183, 13);
            this.TxtMainGroupCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMainGroupCode.MaxLength = 50;
            this.TxtMainGroupCode.Name = "TxtMainGroupCode";
            this.TxtMainGroupCode.Size = new System.Drawing.Size(59, 21);
            this.TxtMainGroupCode.TabIndex = 1;
            this.TxtMainGroupCode.Tag = "S Main Group Code";
            this.TxtMainGroupCode.TextChanged += new System.EventHandler(this.TxtMainGroupCode_TextChanged);
            this.TxtMainGroupCode.DoubleClick += new System.EventHandler(this.TxtMainGroupCode_DoubleClick);
            this.TxtMainGroupCode.Enter += new System.EventHandler(this.TxtMainGroupCode_Enter);
            this.TxtMainGroupCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainGroupCode_KeyDown);
            this.TxtMainGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupCode_KeyPress);
            this.TxtMainGroupCode.Leave += new System.EventHandler(this.TxtMainGroupCode_Leave);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.button2);
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.c1FlexGrid1Earn);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.TxtSSubGroup);
            this.GrpEdit.Controls.Add(this.label1);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtSSubGroupName);
            this.GrpEdit.Location = new System.Drawing.Point(5, 154);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(688, 343);
            this.GrpEdit.TabIndex = 7;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(437, 13);
            this.button2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(75, 30);
            this.button2.TabIndex = 10;
            this.button2.Text = "Get";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(553, 298);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.CmbPageSize.TabIndex = 20;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // groupBox1
            // 
            this.groupBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox1.Controls.Add(this.Page);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnGo);
            this.groupBox1.Controls.Add(this.TxtPageNo);
            this.groupBox1.Controls.Add(this.lblPageDesc);
            this.groupBox1.Location = new System.Drawing.Point(29, 282);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(295, 51);
            this.groupBox1.TabIndex = 12;
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(173, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 18;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 18);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 13;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(33, 18);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 14;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 18);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 15;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 18);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 16;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(242, 17);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 23);
            this.BtnGo.TabIndex = 19;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(123, 19);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(46, 21);
            this.TxtPageNo.TabIndex = 17;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // c1FlexGrid1Earn
            // 
            this.c1FlexGrid1Earn.AllowDelete = true;
            this.c1FlexGrid1Earn.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.c1FlexGrid1Earn.AllowEditing = false;
            this.c1FlexGrid1Earn.AutoGenerateColumns = false;
            this.c1FlexGrid1Earn.ColumnInfo = resources.GetString("c1FlexGrid1Earn.ColumnInfo");
            this.c1FlexGrid1Earn.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1Earn.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1Earn.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1Earn.Location = new System.Drawing.Point(29, 54);
            this.c1FlexGrid1Earn.Name = "c1FlexGrid1Earn";
            this.c1FlexGrid1Earn.Rows.Count = 2;
            this.c1FlexGrid1Earn.Rows.DefaultSize = 20;
            this.c1FlexGrid1Earn.Size = new System.Drawing.Size(652, 232);
            this.c1FlexGrid1Earn.StyleInfo = resources.GetString("c1FlexGrid1Earn.StyleInfo");
            this.c1FlexGrid1Earn.TabIndex = 11;
            this.c1FlexGrid1Earn.TabStop = false;
            this.c1FlexGrid1Earn.Click += new System.EventHandler(this.c1FlexGrid1Earn_Click);
            this.c1FlexGrid1Earn.MouseClick += new System.Windows.Forms.MouseEventHandler(this.c1FlexGrid1Earn_MouseClick);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(481, 301);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 18;
            this.label5.Text = "Page Size :";
            // 
            // TxtSSubGroup
            // 
            this.TxtSSubGroup.BackColor = System.Drawing.Color.LightGray;
            this.TxtSSubGroup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSubGroup.Enabled = false;
            this.TxtSSubGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSubGroup.Location = new System.Drawing.Point(251, 18);
            this.TxtSSubGroup.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSubGroup.MaxLength = 50;
            this.TxtSSubGroup.Name = "TxtSSubGroup";
            this.TxtSSubGroup.ReadOnly = true;
            this.TxtSSubGroup.Size = new System.Drawing.Size(130, 21);
            this.TxtSSubGroup.TabIndex = 9;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(42, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(72, 15);
            this.label1.TabIndex = 5;
            this.label1.Text = "Sub Group :";
            // 
            // FrmSubGroupMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(698, 500);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSubGroupMaster";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Sub Group";
            this.Activated += new System.EventHandler(this.FrmSubGroupMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSubGroupMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmSubGroupMaster_Load);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1Earn)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDepartmentCode;
        private System.Windows.Forms.TextBox TxtGrpCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDepartmentName;
        private System.Windows.Forms.TextBox TxtGrpName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSSubGroupName;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblMainGroupName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtMainGroupCode;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.TextBox TxtMainGroupName;
        private System.Windows.Forms.TextBox TxtSSubGroup;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1Earn;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.CheckBox chkBankSt;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Button button2;
    }
}