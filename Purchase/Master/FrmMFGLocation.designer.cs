namespace SWOT_MFG
{
    partial class FrmMFGLocation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMFGLocation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblPrefix = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtPrefix = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSType = new System.Windows.Forms.Label();
            this.TxtSType = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.TxtName = new System.Windows.Forms.TextBox();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.LblCode = new System.Windows.Forms.Label();
            this.LblType = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.txtDivsionCode = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdDeprtment = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Division = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDeprtment)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(669, 102);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblPrefix
            // 
            this.LblPrefix.AutoSize = true;
            this.LblPrefix.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPrefix.Location = new System.Drawing.Point(554, 60);
            this.LblPrefix.Name = "LblPrefix";
            this.LblPrefix.Size = new System.Drawing.Size(44, 15);
            this.LblPrefix.TabIndex = 6;
            this.LblPrefix.Text = "Prefix :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(400, 92);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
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
            this.BtnSubmit.Location = new System.Drawing.Point(298, 92);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtPrefix
            // 
            this.TxtPrefix.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPrefix.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrefix.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPrefix.Location = new System.Drawing.Point(601, 57);
            this.TxtPrefix.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtPrefix.MaxLength = 100;
            this.TxtPrefix.Name = "TxtPrefix";
            this.TxtPrefix.Size = new System.Drawing.Size(175, 21);
            this.TxtPrefix.TabIndex = 3;
            this.TxtPrefix.Tag = "";
            this.TxtPrefix.Validated += new System.EventHandler(this.TxtDepartmentName_Validated);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(685, 18);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSType
            // 
            this.LblSType.AutoSize = true;
            this.LblSType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSType.Location = new System.Drawing.Point(16, 24);
            this.LblSType.Name = "LblSType";
            this.LblSType.Size = new System.Drawing.Size(39, 15);
            this.LblSType.TabIndex = 3;
            this.LblSType.Text = "Type :";
            // 
            // TxtSType
            // 
            this.TxtSType.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSType.Location = new System.Drawing.Point(58, 22);
            this.TxtSType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSType.MaxLength = 50;
            this.TxtSType.Name = "TxtSType";
            this.TxtSType.Size = new System.Drawing.Size(110, 21);
            this.TxtSType.TabIndex = 0;
            this.TxtSType.Tag = "";
            this.TxtSType.TextChanged += new System.EventHandler(this.TxtSDepartmentCode_TextChanged);
            this.TxtSType.DoubleClick += new System.EventHandler(this.TxtSDepartmentCode_DoubleClick);
            this.TxtSType.Enter += new System.EventHandler(this.TxtSDepartmentCode_Enter);
            this.TxtSType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSDepartmentCode_KeyDown);
            this.TxtSType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDepartmentCode_KeyPress);
            this.TxtSType.Leave += new System.EventHandler(this.TxtSDepartmentCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(172, 24);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.LblHp1);
            this.GrpAdd.Controls.Add(this.TxtName);
            this.GrpAdd.Controls.Add(this.TxtCode);
            this.GrpAdd.Controls.Add(this.LblCode);
            this.GrpAdd.Controls.Add(this.LblType);
            this.GrpAdd.Controls.Add(this.CmbType);
            this.GrpAdd.Controls.Add(this.txtDivsionCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtPrefix);
            this.GrpAdd.Controls.Add(this.LblPrefix);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(6, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(798, 135);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(321, 57);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 23;
            this.label2.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(172, 23);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 22;
            this.LblS2.Text = "*";
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(337, 56);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(105, 15);
            this.LblHp1.TabIndex = 5;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // TxtName
            // 
            this.TxtName.AcceptsReturn = true;
            this.TxtName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtName.Location = new System.Drawing.Point(134, 54);
            this.TxtName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtName.MaxLength = 100;
            this.TxtName.Name = "TxtName";
            this.TxtName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtName.Size = new System.Drawing.Size(184, 21);
            this.TxtName.TabIndex = 2;
            this.TxtName.Tag = "S Location Name";
            // 
            // TxtCode
            // 
            this.TxtCode.BackColor = System.Drawing.Color.White;
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCode.Location = new System.Drawing.Point(60, 54);
            this.TxtCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtCode.MaxLength = 100;
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.ReadOnly = true;
            this.TxtCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCode.Size = new System.Drawing.Size(74, 21);
            this.TxtCode.TabIndex = 1;
            this.TxtCode.TabStop = false;
            this.TxtCode.Tag = "S Location Code";
            this.TxtCode.DoubleClick += new System.EventHandler(this.TxtCode_DoubleClick);
            this.TxtCode.Enter += new System.EventHandler(this.TxtCode_Enter);
            this.TxtCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCode_KeyDown);
            this.TxtCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCode_KeyPress);
            this.TxtCode.Leave += new System.EventHandler(this.TxtCode_Leave);
            this.TxtCode.Validated += new System.EventHandler(this.TxtCode_Validated);
            // 
            // LblCode
            // 
            this.LblCode.AutoSize = true;
            this.LblCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCode.ForeColor = System.Drawing.Color.Black;
            this.LblCode.Location = new System.Drawing.Point(16, 57);
            this.LblCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCode.Name = "LblCode";
            this.LblCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCode.Size = new System.Drawing.Size(42, 15);
            this.LblCode.TabIndex = 19;
            this.LblCode.Text = "Code :";
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblType.Location = new System.Drawing.Point(19, 23);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(39, 15);
            this.LblType.TabIndex = 18;
            this.LblType.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.BackColor = System.Drawing.Color.White;
            this.CmbType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Location",
            "Vendor"});
            this.CmbType.Location = new System.Drawing.Point(61, 20);
            this.CmbType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(110, 23);
            this.CmbType.Sorted = true;
            this.CmbType.TabIndex = 0;
            this.CmbType.Tag = "S Type";
            this.CmbType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbDivision_KeyDown);
            this.CmbType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbDivision_KeyPress);
            // 
            // txtDivsionCode
            // 
            this.txtDivsionCode.BackColor = System.Drawing.SystemColors.Window;
            this.txtDivsionCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDivsionCode.Location = new System.Drawing.Point(63, 54);
            this.txtDivsionCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtDivsionCode.MaxLength = 50;
            this.txtDivsionCode.Name = "txtDivsionCode";
            this.txtDivsionCode.Size = new System.Drawing.Size(110, 21);
            this.txtDivsionCode.TabIndex = 17;
            this.txtDivsionCode.Tag = "";
            this.txtDivsionCode.Visible = false;
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSType);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdDeprtment);
            this.GrpEdit.Controls.Add(this.TxtSType);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 141);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(800, 344);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdDeprtment
            // 
            this.GrdDeprtment.BackgroundColor = System.Drawing.Color.White;
            this.GrdDeprtment.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDeprtment.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdDeprtment.ColumnHeadersHeight = 40;
            this.GrdDeprtment.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdDeprtment.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.Division,
            this.Column1,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdDeprtment.GridColor = System.Drawing.Color.Black;
            this.GrdDeprtment.Location = new System.Drawing.Point(15, 56);
            this.GrdDeprtment.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdDeprtment.Name = "GrdDeprtment";
            this.GrdDeprtment.RowHeadersWidth = 70;
            this.GrdDeprtment.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdDeprtment.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdDeprtment.Size = new System.Drawing.Size(770, 278);
            this.GrdDeprtment.TabIndex = 1;
            this.GrdDeprtment.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDeprtment_CellContentClick);
            this.GrdDeprtment.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdDeprtment_RowsAdded);
            this.GrdDeprtment.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdDeprtment_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Type";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DepartmentName
            // 
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Prefix";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Division
            // 
            this.Division.HeaderText = "Code";
            this.Division.Name = "Division";
            this.Division.Width = 150;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Name";
            this.Column1.Name = "Column1";
            this.Column1.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.FillWeight = 44.44698F;
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 56;
            // 
            // GrdDelete
            // 
            this.GrdDelete.FillWeight = 57.27144F;
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 73;
            // 
            // FrmMFGLocation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(807, 487);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMFGLocation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "MFG Location";
            this.Activated += new System.EventHandler(this.FrmMFGLocation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMFGLocation_FormClosing);
            this.Load += new System.EventHandler(this.FrmMFGLocation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmMFGLocation_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDeprtment)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblPrefix;
        private System.Windows.Forms.TextBox TxtPrefix;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSType;
        private System.Windows.Forms.TextBox TxtSType;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdDeprtment;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.TextBox txtDivsionCode;
        public System.Windows.Forms.TextBox TxtName;
        public System.Windows.Forms.TextBox TxtCode;
        public System.Windows.Forms.Label LblCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Division;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}