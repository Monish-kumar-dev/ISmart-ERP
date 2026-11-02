namespace SWOT_MFG
{
    partial class FrmCostCategory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCostCategory));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblCostCategoryCode = new System.Windows.Forms.Label();
            this.LblCategoryName = new System.Windows.Forms.Label();
            this.TxtCostCategoryCode = new System.Windows.Forms.TextBox();
            this.TxtCostCategoryName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblSCostCategorytCode = new System.Windows.Forms.Label();
            this.TxtSCostCategoryCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtShortName = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdCostCategory = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ShortName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(639, 101);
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
            this.LblS2.Location = new System.Drawing.Point(745, 23);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblCostCategoryCode
            // 
            this.LblCostCategoryCode.AutoSize = true;
            this.LblCostCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCostCategoryCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCostCategoryCode.Location = new System.Drawing.Point(28, 22);
            this.LblCostCategoryCode.Name = "LblCostCategoryCode";
            this.LblCostCategoryCode.Size = new System.Drawing.Size(120, 15);
            this.LblCostCategoryCode.TabIndex = 4;
            this.LblCostCategoryCode.Text = "Cost Category Code :";
            // 
            // LblCategoryName
            // 
            this.LblCategoryName.AutoSize = true;
            this.LblCategoryName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCategoryName.Location = new System.Drawing.Point(374, 23);
            this.LblCategoryName.Name = "LblCategoryName";
            this.LblCategoryName.Size = new System.Drawing.Size(125, 15);
            this.LblCategoryName.TabIndex = 6;
            this.LblCategoryName.Text = "Cost Category Name :";
            // 
            // TxtCostCategoryCode
            // 
            this.TxtCostCategoryCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCategoryCode.Location = new System.Drawing.Point(149, 21);
            this.TxtCostCategoryCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCostCategoryCode.MaxLength = 50;
            this.TxtCostCategoryCode.Name = "TxtCostCategoryCode";
            this.TxtCostCategoryCode.ReadOnly = true;
            this.TxtCostCategoryCode.Size = new System.Drawing.Size(110, 21);
            this.TxtCostCategoryCode.TabIndex = 0;
            this.TxtCostCategoryCode.Tag = "S Cost Category Code";
            this.TxtCostCategoryCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCategoryCode_KeyDown);
            this.TxtCostCategoryCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCategoryCode_KeyPress);
            this.TxtCostCategoryCode.Validated += new System.EventHandler(this.TxtCostCategoryCode_Validated);
            // 
            // TxtCostCategoryName
            // 
            this.TxtCostCategoryName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCostCategoryName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCostCategoryName.Location = new System.Drawing.Point(502, 22);
            this.TxtCostCategoryName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCostCategoryName.MaxLength = 500;
            this.TxtCostCategoryName.Name = "TxtCostCategoryName";
            this.TxtCostCategoryName.Size = new System.Drawing.Size(240, 21);
            this.TxtCostCategoryName.TabIndex = 1;
            this.TxtCostCategoryName.Tag = "S Cost Category Name";
            this.TxtCostCategoryName.Validated += new System.EventHandler(this.TxtCostCategoryName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(262, 22);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // LblSCostCategorytCode
            // 
            this.LblSCostCategorytCode.AutoSize = true;
            this.LblSCostCategorytCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCostCategorytCode.Location = new System.Drawing.Point(35, 30);
            this.LblSCostCategorytCode.Name = "LblSCostCategorytCode";
            this.LblSCostCategorytCode.Size = new System.Drawing.Size(120, 15);
            this.LblSCostCategorytCode.TabIndex = 3;
            this.LblSCostCategorytCode.Text = "Cost Category Code :";
            // 
            // TxtSCostCategoryCode
            // 
            this.TxtSCostCategoryCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCostCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCostCategoryCode.Location = new System.Drawing.Point(156, 28);
            this.TxtSCostCategoryCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCostCategoryCode.MaxLength = 50;
            this.TxtSCostCategoryCode.Name = "TxtSCostCategoryCode";
            this.TxtSCostCategoryCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSCostCategoryCode.TabIndex = 0;
            this.TxtSCostCategoryCode.Tag = "";
            this.TxtSCostCategoryCode.TextChanged += new System.EventHandler(this.TxtSCostCategoryCode_TextChanged);
            this.TxtSCostCategoryCode.DoubleClick += new System.EventHandler(this.TxtSCostCategoryCode_DoubleClick);
            this.TxtSCostCategoryCode.Enter += new System.EventHandler(this.TxtSCostCategoryCode_Enter);
            this.TxtSCostCategoryCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCostCategoryCode_KeyDown);
            this.TxtSCostCategoryCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCostCategoryCode_KeyPress);
            this.TxtSCostCategoryCode.Leave += new System.EventHandler(this.TxtSCostCategoryCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(271, 30);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.TxtShortName);
            this.GrpAdd.Controls.Add(this.LblCostCategoryCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtCostCategoryCode);
            this.GrpAdd.Controls.Add(this.TxtCostCategoryName);
            this.GrpAdd.Controls.Add(this.LblCategoryName);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(790, 125);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(262, 50);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 11;
            this.label2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(69, 51);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(79, 15);
            this.label1.TabIndex = 10;
            this.label1.Text = "Short Name :";
            // 
            // TxtShortName
            // 
            this.TxtShortName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtShortName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtShortName.Location = new System.Drawing.Point(149, 49);
            this.TxtShortName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtShortName.MaxLength = 5;
            this.TxtShortName.Name = "TxtShortName";
            this.TxtShortName.Size = new System.Drawing.Size(110, 21);
            this.TxtShortName.TabIndex = 9;
            this.TxtShortName.Tag = "S Short Name";
            this.TxtShortName.TextChanged += new System.EventHandler(this.TxtShortName_TextChanged);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(317, 83);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(417, 83);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSCostCategorytCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdCostCategory);
            this.GrpEdit.Controls.Add(this.TxtSCostCategoryCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 130);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(790, 395);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdCostCategory
            // 
            this.GrdCostCategory.BackgroundColor = System.Drawing.Color.White;
            this.GrdCostCategory.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCostCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCostCategory.ColumnHeadersHeight = 40;
            this.GrdCostCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCostCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.ShortName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdCostCategory.GridColor = System.Drawing.Color.Black;
            this.GrdCostCategory.Location = new System.Drawing.Point(63, 68);
            this.GrdCostCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdCostCategory.Name = "GrdCostCategory";
            this.GrdCostCategory.RowHeadersWidth = 70;
            this.GrdCostCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCostCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdCostCategory.Size = new System.Drawing.Size(623, 295);
            this.GrdCostCategory.TabIndex = 1;
            this.GrdCostCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCostCategory_CellContentClick);
            this.GrdCostCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCostCategory_RowsAdded);
            this.GrdCostCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCostCategory_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.DataPropertyName = "CostCategoryCode";
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Cost Category Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DepartmentName
            // 
            this.DepartmentName.DataPropertyName = "CostCategoryName";
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Cost Category Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 150;
            // 
            // ShortName
            // 
            this.ShortName.DataPropertyName = "ShortName";
            this.ShortName.HeaderText = "Short Name";
            this.ShortName.Name = "ShortName";
            this.ShortName.Width = 120;
            // 
            // GrdEdit
            // 
            this.GrdEdit.FillWeight = 44.44698F;
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.FillWeight = 57.27144F;
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(567, 18);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.FillWeight = 44.44698F;
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.ToolTipText = "Edit";
            this.dataGridViewImageColumn1.Width = 56;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.FillWeight = 57.27144F;
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.ToolTipText = "Delete";
            this.dataGridViewImageColumn2.Width = 73;
            // 
            // FrmCostCategory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(799, 532);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCostCategory";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Cost Category";
            this.Activated += new System.EventHandler(this.FrmCostCategory_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCostCategory_FormClosing);
            this.Load += new System.EventHandler(this.FrmCostCategory_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCostCategory_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblCostCategoryCode;
        private System.Windows.Forms.TextBox TxtCostCategoryCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblCategoryName;
        private System.Windows.Forms.TextBox TxtCostCategoryName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSCostCategorytCode;
        private System.Windows.Forms.TextBox TxtSCostCategoryCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdCostCategory;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtShortName;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn ShortName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}