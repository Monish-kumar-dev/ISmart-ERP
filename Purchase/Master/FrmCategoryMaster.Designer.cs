namespace SWOT_MFG
{
    partial class FrmCategoryMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCategoryMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.LblCatCode = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtCatName = new System.Windows.Forms.TextBox();
            this.TxtCatCode = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblcatName = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdCategory = new SWOT_MFG.DataGridViewEx();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.LblSDepartmentCode = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtSCatCode = new System.Windows.Forms.TextBox();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblCatCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtCatName);
            this.GrpAdd.Controls.Add(this.TxtCatCode);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblcatName);
            this.GrpAdd.Location = new System.Drawing.Point(5, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(532, 119);
            this.GrpAdd.TabIndex = 2;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // LblCatCode
            // 
            this.LblCatCode.AutoSize = true;
            this.LblCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCatCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCatCode.Location = new System.Drawing.Point(63, 19);
            this.LblCatCode.Name = "LblCatCode";
            this.LblCatCode.Size = new System.Drawing.Size(93, 15);
            this.LblCatCode.TabIndex = 4;
            this.LblCatCode.Text = "Category Code :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(295, 18);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // TxtCatName
            // 
            this.TxtCatName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCatName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatName.Location = new System.Drawing.Point(159, 44);
            this.TxtCatName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCatName.MaxLength = 100;
            this.TxtCatName.Name = "TxtCatName";
            this.TxtCatName.Size = new System.Drawing.Size(203, 21);
            this.TxtCatName.TabIndex = 1;
            this.TxtCatName.Tag = "S Category Name";
            // 
            // TxtCatCode
            // 
            this.TxtCatCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatCode.Location = new System.Drawing.Point(159, 16);
            this.TxtCatCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCatCode.MaxLength = 50;
            this.TxtCatCode.Name = "TxtCatCode";
            this.TxtCatCode.Size = new System.Drawing.Size(133, 21);
            this.TxtCatCode.TabIndex = 0;
            this.TxtCatCode.Tag = "S Category Code";
            this.TxtCatCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCatCode_KeyDown);
            this.TxtCatCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCatCode_KeyPress);
            this.TxtCatCode.Validated += new System.EventHandler(this.TxtCatCode_Validated);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(406, 96);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(167, 77);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(367, 48);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(266, 77);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblcatName
            // 
            this.LblcatName.AutoSize = true;
            this.LblcatName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblcatName.Location = new System.Drawing.Point(58, 47);
            this.LblcatName.Name = "LblcatName";
            this.LblcatName.Size = new System.Drawing.Size(98, 15);
            this.LblcatName.TabIndex = 6;
            this.LblcatName.Text = "Category Name :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.GrdCategory);
            this.GrpEdit.Controls.Add(this.LblSDepartmentCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSCatCode);
            this.GrpEdit.Location = new System.Drawing.Point(5, 125);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(532, 284);
            this.GrpEdit.TabIndex = 3;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdCategory
            // 
            this.GrdCategory.BackgroundColor = System.Drawing.Color.White;
            this.GrdCategory.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCategory.ColumnHeadersHeight = 40;
            this.GrdCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentName,
            this.DepartmentCode,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdCategory.GridColor = System.Drawing.Color.Black;
            this.GrdCategory.Location = new System.Drawing.Point(7, 53);
            this.GrdCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdCategory.Name = "GrdCategory";
            this.GrdCategory.RowHeadersWidth = 70;
            this.GrdCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdCategory.Size = new System.Drawing.Size(516, 222);
            this.GrdCategory.TabIndex = 1;
            this.GrdCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdCategory_CellContentClick);
            this.GrdCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCategory_RowsAdded);
            this.GrdCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCategory_RowsRemoved);
            // 
            // DepartmentName
            // 
            this.DepartmentName.HeaderText = "Group Code";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 150;
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "Group Name";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 175;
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
            // LblSDepartmentCode
            // 
            this.LblSDepartmentCode.AutoSize = true;
            this.LblSDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDepartmentCode.Location = new System.Drawing.Point(28, 21);
            this.LblSDepartmentCode.Name = "LblSDepartmentCode";
            this.LblSDepartmentCode.Size = new System.Drawing.Size(96, 15);
            this.LblSDepartmentCode.TabIndex = 3;
            this.LblSDepartmentCode.Text = "Category Code  :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(383, 14);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(241, 21);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // TxtSCatCode
            // 
            this.TxtSCatCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCatCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCatCode.Location = new System.Drawing.Point(127, 18);
            this.TxtSCatCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSCatCode.MaxLength = 50;
            this.TxtSCatCode.Name = "TxtSCatCode";
            this.TxtSCatCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSCatCode.TabIndex = 0;
            this.TxtSCatCode.Tag = "";
            this.TxtSCatCode.TextChanged += new System.EventHandler(this.TxtSCatCode_TextChanged);
            this.TxtSCatCode.DoubleClick += new System.EventHandler(this.TxtSCatCode_DoubleClick);
            this.TxtSCatCode.Enter += new System.EventHandler(this.TxtSCatCode_Enter);
            this.TxtSCatCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCatCode_KeyDown);
            this.TxtSCatCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCatCode_KeyPress);
            this.TxtSCatCode.Leave += new System.EventHandler(this.TxtSCatCode_Leave);
            // 
            // FrmCategoryMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(543, 410);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Name = "FrmCategoryMaster";
            this.Text = "Category Master";
            this.Activated += new System.EventHandler(this.FrmCategoryMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCategoryMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmCategoryMaster_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCategoryMaster_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label LblCatCode;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtCatName;
        private System.Windows.Forms.TextBox TxtCatCode;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblcatName;
        private System.Windows.Forms.GroupBox GrpEdit;
        private SWOT_MFG.DataGridViewEx GrdCategory;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.Label LblSDepartmentCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtSCatCode;
    }
}