namespace SWOT_MFG
{
    partial class FrmTDSCategory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTDSCategory));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblTDSCode = new System.Windows.Forms.Label();
            this.LblTDSName = new System.Windows.Forms.Label();
            this.TxtTDSCode = new System.Windows.Forms.TextBox();
            this.TxtTDSName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblSTDSCode = new System.Windows.Forms.Label();
            this.TxtSTDSCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSection = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdTDSCategory = new SWOT_MFG.DataGridViewEx();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(520, 72);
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
            this.LblS2.Location = new System.Drawing.Point(664, 21);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblTDSCode
            // 
            this.LblTDSCode.AutoSize = true;
            this.LblTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDSCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTDSCode.Location = new System.Drawing.Point(22, 19);
            this.LblTDSCode.Name = "LblTDSCode";
            this.LblTDSCode.Size = new System.Drawing.Size(98, 15);
            this.LblTDSCode.TabIndex = 4;
            this.LblTDSCode.Text = "TDS Type Code :";
            // 
            // LblTDSName
            // 
            this.LblTDSName.AutoSize = true;
            this.LblTDSName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDSName.Location = new System.Drawing.Point(315, 18);
            this.LblTDSName.Name = "LblTDSName";
            this.LblTDSName.Size = new System.Drawing.Size(103, 15);
            this.LblTDSName.TabIndex = 6;
            this.LblTDSName.Text = "TDS Type Name :";
            // 
            // TxtTDSCode
            // 
            this.TxtTDSCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDSCode.Location = new System.Drawing.Point(124, 18);
            this.TxtTDSCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDSCode.MaxLength = 50;
            this.TxtTDSCode.Name = "TxtTDSCode";
            this.TxtTDSCode.ReadOnly = true;
            this.TxtTDSCode.Size = new System.Drawing.Size(110, 21);
            this.TxtTDSCode.TabIndex = 0;
            this.TxtTDSCode.Tag = "S TDS Type Code";
            this.TxtTDSCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtTDSCode_KeyDown);
            this.TxtTDSCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTDSCode_KeyPress);
            this.TxtTDSCode.Validated += new System.EventHandler(this.TxtTDSCode_Validated);
            // 
            // TxtTDSName
            // 
            this.TxtTDSName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTDSName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDSName.Location = new System.Drawing.Point(421, 17);
            this.TxtTDSName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDSName.MaxLength = 500;
            this.TxtTDSName.Name = "TxtTDSName";
            this.TxtTDSName.Size = new System.Drawing.Size(240, 21);
            this.TxtTDSName.TabIndex = 1;
            this.TxtTDSName.Tag = "S TDS Type Name";
            this.TxtTDSName.Validated += new System.EventHandler(this.TxtStateName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(237, 22);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // LblSTDSCode
            // 
            this.LblSTDSCode.AutoSize = true;
            this.LblSTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSTDSCode.Location = new System.Drawing.Point(23, 18);
            this.LblSTDSCode.Name = "LblSTDSCode";
            this.LblSTDSCode.Size = new System.Drawing.Size(98, 15);
            this.LblSTDSCode.TabIndex = 3;
            this.LblSTDSCode.Text = "TDS Type Code :";
            // 
            // TxtSTDSCode
            // 
            this.TxtSTDSCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSTDSCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTDSCode.Location = new System.Drawing.Point(124, 16);
            this.TxtSTDSCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSTDSCode.MaxLength = 50;
            this.TxtSTDSCode.Name = "TxtSTDSCode";
            this.TxtSTDSCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSTDSCode.TabIndex = 0;
            this.TxtSTDSCode.Tag = "";
            this.TxtSTDSCode.TextChanged += new System.EventHandler(this.TxtSTDSCode_TextChanged);
            this.TxtSTDSCode.DoubleClick += new System.EventHandler(this.TxtSTDSCode_DoubleClick);
            this.TxtSTDSCode.Enter += new System.EventHandler(this.TxtSTDSCode_Enter);
            this.TxtSTDSCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTDSCode_KeyDown);
            this.TxtSTDSCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTDSCode_KeyPress);
            this.TxtSTDSCode.Leave += new System.EventHandler(this.TxtSTDSCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(238, 18);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.TxtSection);
            this.GrpAdd.Controls.Add(this.LblTDSCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtTDSCode);
            this.GrpAdd.Controls.Add(this.TxtTDSName);
            this.GrpAdd.Controls.Add(this.LblTDSName);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(689, 103);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(66, 44);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(54, 15);
            this.label1.TabIndex = 10;
            this.label1.Text = "Section :";
            // 
            // TxtSection
            // 
            this.TxtSection.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSection.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSection.Location = new System.Drawing.Point(124, 43);
            this.TxtSection.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSection.MaxLength = 50;
            this.TxtSection.Name = "TxtSection";
            this.TxtSection.Size = new System.Drawing.Size(110, 21);
            this.TxtSection.TabIndex = 9;
            this.TxtSection.Tag = "";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(244, 64);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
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
            this.BtnCancel.Location = new System.Drawing.Point(344, 64);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSTDSCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdTDSCategory);
            this.GrpEdit.Controls.Add(this.TxtSTDSCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 109);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(689, 307);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdTDSCategory
            // 
            this.GrdTDSCategory.BackgroundColor = System.Drawing.Color.White;
            this.GrdTDSCategory.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTDSCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdTDSCategory.ColumnHeadersHeight = 40;
            this.GrdTDSCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdTDSCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdTDSCategory.GridColor = System.Drawing.Color.Black;
            this.GrdTDSCategory.Location = new System.Drawing.Point(69, 54);
            this.GrdTDSCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdTDSCategory.Name = "GrdTDSCategory";
            this.GrdTDSCategory.RowHeadersWidth = 50;
            this.GrdTDSCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdTDSCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdTDSCategory.Size = new System.Drawing.Size(537, 237);
            this.GrdTDSCategory.TabIndex = 1;
            this.GrdTDSCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSCategory_CellContentClick);
            this.GrdTDSCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTDSCategory_RowsAdded);
            this.GrdTDSCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdTDSCategory_RowsRemoved);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(486, 12);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Sho&w All";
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
            // DepartmentCode
            // 
            this.DepartmentCode.DataPropertyName = "TDSTypeCode";
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "TDS Type Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 135;
            // 
            // DepartmentName
            // 
            this.DepartmentName.DataPropertyName = "TDSTypeName";
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "TDS Type Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 160;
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
            // FrmTDSCategory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(699, 420);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTDSCategory";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "TDS Category";
            this.Activated += new System.EventHandler(this.FrmState_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmState_FormClosing);
            this.Load += new System.EventHandler(this.FrmState_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmState_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblTDSCode;
        private System.Windows.Forms.TextBox TxtTDSCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblTDSName;
        private System.Windows.Forms.TextBox TxtTDSName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSTDSCode;
        private System.Windows.Forms.TextBox TxtSTDSCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdTDSCategory;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSection;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}