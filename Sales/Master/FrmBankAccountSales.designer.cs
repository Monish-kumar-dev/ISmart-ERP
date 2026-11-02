namespace SWOT_MFG
{
    partial class FrmBankAccountSales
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBankAccountSales));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblIFSCode = new System.Windows.Forms.Label();
            this.TxtIFSCode = new System.Windows.Forms.TextBox();
            this.TxtMICRCode = new System.Windows.Forms.TextBox();
            this.LblMICRCode = new System.Windows.Forms.Label();
            this.txtAddress = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblBank = new System.Windows.Forms.Label();
            this.txtBankName = new System.Windows.Forms.TextBox();
            this.TxtBankCode = new System.Windows.Forms.TextBox();
            this.LBL4 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblAccountNo = new System.Windows.Forms.Label();
            this.LblAccountName = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtAccountNo = new System.Windows.Forms.TextBox();
            this.TxtAccountName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.GrdBankAccount = new SWOT_MFG.DataGridViewEx();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDesignationCode = new System.Windows.Forms.Label();
            this.TxtSBankCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.TxtBranch = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBankAccount)).BeginInit();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblIFSCode
            // 
            this.LblIFSCode.AutoSize = true;
            this.LblIFSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblIFSCode.Location = new System.Drawing.Point(438, 137);
            this.LblIFSCode.Name = "LblIFSCode";
            this.LblIFSCode.Size = new System.Drawing.Size(63, 15);
            this.LblIFSCode.TabIndex = 26;
            this.LblIFSCode.Text = "IFS Code :";
            // 
            // TxtIFSCode
            // 
            this.TxtIFSCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtIFSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIFSCode.Location = new System.Drawing.Point(504, 135);
            this.TxtIFSCode.MaxLength = 100;
            this.TxtIFSCode.Name = "TxtIFSCode";
            this.TxtIFSCode.Size = new System.Drawing.Size(200, 21);
            this.TxtIFSCode.TabIndex = 5;
            this.TxtIFSCode.Tag = "";
            // 
            // TxtMICRCode
            // 
            this.TxtMICRCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMICRCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMICRCode.Location = new System.Drawing.Point(99, 135);
            this.TxtMICRCode.MaxLength = 100;
            this.TxtMICRCode.Name = "TxtMICRCode";
            this.TxtMICRCode.Size = new System.Drawing.Size(200, 21);
            this.TxtMICRCode.TabIndex = 4;
            this.TxtMICRCode.Tag = "";
            // 
            // LblMICRCode
            // 
            this.LblMICRCode.AutoSize = true;
            this.LblMICRCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMICRCode.Location = new System.Drawing.Point(19, 137);
            this.LblMICRCode.Name = "LblMICRCode";
            this.LblMICRCode.Size = new System.Drawing.Size(76, 15);
            this.LblMICRCode.TabIndex = 23;
            this.LblMICRCode.Text = "MICR Code :";
            this.LblMICRCode.Click += new System.EventHandler(this.LblMICRCode_Click);
            // 
            // txtAddress
            // 
            this.txtAddress.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAddress.Location = new System.Drawing.Point(99, 71);
            this.txtAddress.Multiline = true;
            this.txtAddress.Name = "txtAddress";
            this.txtAddress.Size = new System.Drawing.Size(605, 57);
            this.txtAddress.TabIndex = 3;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(38, 74);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(57, 15);
            this.label2.TabIndex = 19;
            this.label2.Text = "Address :";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // LblBank
            // 
            this.LblBank.AutoSize = true;
            this.LblBank.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBank.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblBank.Location = new System.Drawing.Point(22, 18);
            this.LblBank.Name = "LblBank";
            this.LblBank.Size = new System.Drawing.Size(73, 15);
            this.LblBank.TabIndex = 17;
            this.LblBank.Text = "Bank Code :";
            this.LblBank.Click += new System.EventHandler(this.LblBank_Click);
            // 
            // txtBankName
            // 
            this.txtBankName.BackColor = System.Drawing.SystemColors.Window;
            this.txtBankName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtBankName.Location = new System.Drawing.Point(184, 15);
            this.txtBankName.MaxLength = 50;
            this.txtBankName.Name = "txtBankName";
            this.txtBankName.Size = new System.Drawing.Size(211, 21);
            this.txtBankName.TabIndex = 0;
            this.txtBankName.Tag = "S Bank Name";
            // 
            // TxtBankCode
            // 
            this.TxtBankCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtBankCode.Enabled = false;
            this.TxtBankCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBankCode.Location = new System.Drawing.Point(99, 15);
            this.TxtBankCode.MaxLength = 50;
            this.TxtBankCode.Name = "TxtBankCode";
            this.TxtBankCode.ReadOnly = true;
            this.TxtBankCode.Size = new System.Drawing.Size(86, 21);
            this.TxtBankCode.TabIndex = 0;
            this.TxtBankCode.Tag = "S Bank Code";
            // 
            // LBL4
            // 
            this.LBL4.AutoSize = true;
            this.LBL4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LBL4.ForeColor = System.Drawing.Color.Blue;
            this.LBL4.Location = new System.Drawing.Point(402, 18);
            this.LBL4.Name = "LBL4";
            this.LBL4.Size = new System.Drawing.Size(12, 15);
            this.LBL4.TabIndex = 15;
            this.LBL4.Text = "*";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(572, 184);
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
            this.LblS2.Location = new System.Drawing.Point(707, 47);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblAccountNo
            // 
            this.LblAccountNo.AutoSize = true;
            this.LblAccountNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccountNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAccountNo.Location = new System.Drawing.Point(20, 45);
            this.LblAccountNo.Name = "LblAccountNo";
            this.LblAccountNo.Size = new System.Drawing.Size(75, 15);
            this.LblAccountNo.TabIndex = 4;
            this.LblAccountNo.Text = "Account No :";
            this.LblAccountNo.Click += new System.EventHandler(this.LblAccountNo_Click);
            // 
            // LblAccountName
            // 
            this.LblAccountName.AutoSize = true;
            this.LblAccountName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccountName.Location = new System.Drawing.Point(408, 45);
            this.LblAccountName.Name = "LblAccountName";
            this.LblAccountName.Size = new System.Drawing.Size(93, 15);
            this.LblAccountName.TabIndex = 6;
            this.LblAccountName.Text = "Account Name :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(350, 168);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(249, 168);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtAccountNo
            // 
            this.TxtAccountNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountNo.Location = new System.Drawing.Point(99, 43);
            this.TxtAccountNo.MaxLength = 50;
            this.TxtAccountNo.Name = "TxtAccountNo";
            this.TxtAccountNo.Size = new System.Drawing.Size(200, 21);
            this.TxtAccountNo.TabIndex = 1;
            this.TxtAccountNo.Tag = "S Account No";
            // 
            // TxtAccountName
            // 
            this.TxtAccountName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountName.Location = new System.Drawing.Point(504, 43);
            this.TxtAccountName.MaxLength = 100;
            this.TxtAccountName.Name = "TxtAccountName";
            this.TxtAccountName.Size = new System.Drawing.Size(200, 21);
            this.TxtAccountName.TabIndex = 2;
            this.TxtAccountName.Tag = "S Account Name";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(303, 43);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // GrdBankAccount
            // 
            this.GrdBankAccount.BackgroundColor = System.Drawing.Color.White;
            this.GrdBankAccount.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdBankAccount.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdBankAccount.ColumnHeadersHeight = 40;
            this.GrdBankAccount.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdBankAccount.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DesignationCode,
            this.Column1,
            this.Column2,
            this.DesignationName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdBankAccount.GridColor = System.Drawing.Color.Black;
            this.GrdBankAccount.Location = new System.Drawing.Point(12, 54);
            this.GrdBankAccount.Name = "GrdBankAccount";
            this.GrdBankAccount.RowHeadersWidth = 70;
            this.GrdBankAccount.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdBankAccount.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdBankAccount.Size = new System.Drawing.Size(709, 247);
            this.GrdBankAccount.TabIndex = 1;
            this.GrdBankAccount.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdBankAccount_CellContentClick);
            this.GrdBankAccount.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdBankAccount_RowsAdded);
            this.GrdBankAccount.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdBankAccount_RowsRemoved);
            // 
            // DesignationCode
            // 
            this.DesignationCode.HeaderText = "Bank Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationCode.Width = 80;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Bank Name";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 180;
            // 
            // Column2
            // 
            dataGridViewCellStyle2.Format = "F2";
            this.Column2.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column2.HeaderText = "A/C No";
            this.Column2.Name = "Column2";
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 80;
            // 
            // DesignationName
            // 
            dataGridViewCellStyle3.Format = "F2";
            this.DesignationName.DefaultCellStyle = dataGridViewCellStyle3;
            this.DesignationName.HeaderText = "Account Name";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.DesignationName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationName.Width = 175;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 50;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(604, 12);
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
            this.LblSDesignationCode.Location = new System.Drawing.Point(22, 22);
            this.LblSDesignationCode.Name = "LblSDesignationCode";
            this.LblSDesignationCode.Size = new System.Drawing.Size(73, 15);
            this.LblSDesignationCode.TabIndex = 3;
            this.LblSDesignationCode.Text = "Bank Code :";
            // 
            // TxtSBankCode
            // 
            this.TxtSBankCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSBankCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSBankCode.Location = new System.Drawing.Point(99, 20);
            this.TxtSBankCode.MaxLength = 50;
            this.TxtSBankCode.Name = "TxtSBankCode";
            this.TxtSBankCode.Size = new System.Drawing.Size(86, 21);
            this.TxtSBankCode.TabIndex = 0;
            this.TxtSBankCode.Tag = "";
            this.TxtSBankCode.TextChanged += new System.EventHandler(this.TxtSBankCode_TextChanged);
            this.TxtSBankCode.DoubleClick += new System.EventHandler(this.TxtSBankCode_DoubleClick);
            this.TxtSBankCode.Enter += new System.EventHandler(this.TxtSBankCode_Enter);
            this.TxtSBankCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSBankCode_KeyDown);
            this.TxtSBankCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSBankCode_KeyPress);
            this.TxtSBankCode.Leave += new System.EventHandler(this.TxtSBankCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(190, 22);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.TxtBranch);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.LblIFSCode);
            this.GrpAdd.Controls.Add(this.TxtAccountNo);
            this.GrpAdd.Controls.Add(this.TxtIFSCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtMICRCode);
            this.GrpAdd.Controls.Add(this.TxtAccountName);
            this.GrpAdd.Controls.Add(this.LblMICRCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.txtAddress);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.LblAccountName);
            this.GrpAdd.Controls.Add(this.LblBank);
            this.GrpAdd.Controls.Add(this.LblAccountNo);
            this.GrpAdd.Controls.Add(this.txtBankName);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtBankCode);
            this.GrpAdd.Controls.Add(this.LBL4);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(7, 1);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Size = new System.Drawing.Size(732, 210);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // TxtBranch
            // 
            this.TxtBranch.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBranch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBranch.Location = new System.Drawing.Point(504, 15);
            this.TxtBranch.MaxLength = 100;
            this.TxtBranch.Name = "TxtBranch";
            this.TxtBranch.Size = new System.Drawing.Size(200, 21);
            this.TxtBranch.TabIndex = 28;
            this.TxtBranch.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(449, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(52, 15);
            this.label1.TabIndex = 27;
            this.label1.Text = "Branch :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.GrdBankAccount);
            this.GrpEdit.Controls.Add(this.LblSDesignationCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSBankCode);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(7, 212);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Size = new System.Drawing.Size(732, 313);
            this.GrpEdit.TabIndex = 2;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // FrmBankAccountSales
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(746, 532);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBankAccountSales";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Bank Master";
            this.Activated += new System.EventHandler(this.FrmBankAccount_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmBankAccount_FormClosing);
            this.Load += new System.EventHandler(this.FrmBankAccount_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmBankAccount_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdBankAccount)).EndInit();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblAccountNo;
        private System.Windows.Forms.TextBox TxtAccountNo;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblAccountName;
        private System.Windows.Forms.TextBox TxtAccountName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSDesignationCode;
        private System.Windows.Forms.TextBox TxtSBankCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdBankAccount;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtBankCode;
        private System.Windows.Forms.Label LBL4;
        private System.Windows.Forms.TextBox txtBankName;
        private System.Windows.Forms.Label LblBank;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblIFSCode;
        private System.Windows.Forms.TextBox TxtIFSCode;
        private System.Windows.Forms.TextBox TxtMICRCode;
        private System.Windows.Forms.Label LblMICRCode;
        private System.Windows.Forms.TextBox txtAddress;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.TextBox TxtBranch;
        private System.Windows.Forms.Label label1;
    }
}