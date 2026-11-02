namespace SWOT_MFG
{
    partial class FrmWorkCenter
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmWorkCenter));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtUOMName = new System.Windows.Forms.TextBox();
            this.LblUOMName = new System.Windows.Forms.Label();
            this.TxtUOMCode = new System.Windows.Forms.TextBox();
            this.LblUOMCode = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdWarehouse = new System.Windows.Forms.DataGridView();
            this.WorkCenterCategoryCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.WorkCenterCategoryName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TxtSUOMCode = new System.Windows.Forms.TextBox();
            this.LblSUOMCode = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWarehouse)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtUOMName);
            this.GrpAdd.Controls.Add(this.LblUOMName);
            this.GrpAdd.Controls.Add(this.TxtUOMCode);
            this.GrpAdd.Controls.Add(this.LblUOMCode);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(5, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.GrpAdd.Size = new System.Drawing.Size(703, 99);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(529, 66);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(355, 54);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(272, 54);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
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
            this.LblS2.Location = new System.Drawing.Point(683, 21);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(297, 20);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // TxtUOMName
            // 
            this.TxtUOMName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUOMName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUOMName.Location = new System.Drawing.Point(499, 17);
            this.TxtUOMName.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtUOMName.MaxLength = 150;
            this.TxtUOMName.Name = "TxtUOMName";
            this.TxtUOMName.Size = new System.Drawing.Size(176, 21);
            this.TxtUOMName.TabIndex = 1;
            this.TxtUOMName.Tag = "S UOM Name";
            this.TxtUOMName.Validated += new System.EventHandler(this.TXTUOMName_Validated);
            // 
            // LblUOMName
            // 
            this.LblUOMName.AutoSize = true;
            this.LblUOMName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUOMName.Location = new System.Drawing.Point(328, 20);
            this.LblUOMName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblUOMName.Name = "LblUOMName";
            this.LblUOMName.Size = new System.Drawing.Size(165, 15);
            this.LblUOMName.TabIndex = 6;
            this.LblUOMName.Text = "WorkCenter Category Name :";
            // 
            // TxtUOMCode
            // 
            this.TxtUOMCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUOMCode.Location = new System.Drawing.Point(181, 17);
            this.TxtUOMCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtUOMCode.MaxLength = 6;
            this.TxtUOMCode.Name = "TxtUOMCode";
            this.TxtUOMCode.Size = new System.Drawing.Size(110, 21);
            this.TxtUOMCode.TabIndex = 0;
            this.TxtUOMCode.Tag = "S UOM Code";
            this.TxtUOMCode.TextChanged += new System.EventHandler(this.TxtUOMCode_TextChanged);
            this.TxtUOMCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtUOMCode_KeyDown);
            this.TxtUOMCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUOMCode_KeyPress);
            this.TxtUOMCode.Validated += new System.EventHandler(this.TxtUOMCode_Validated);
            // 
            // LblUOMCode
            // 
            this.LblUOMCode.AutoSize = true;
            this.LblUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUOMCode.Location = new System.Drawing.Point(18, 20);
            this.LblUOMCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblUOMCode.Name = "LblUOMCode";
            this.LblUOMCode.Size = new System.Drawing.Size(160, 15);
            this.LblUOMCode.TabIndex = 4;
            this.LblUOMCode.Text = "WorkCenter Category Code :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdWarehouse);
            this.GrpEdit.Controls.Add(this.TxtSUOMCode);
            this.GrpEdit.Controls.Add(this.LblSUOMCode);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(5, 102);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpEdit.Size = new System.Drawing.Size(703, 251);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(304, 27);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(434, 21);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdWarehouse
            // 
            this.GrdWarehouse.BackgroundColor = System.Drawing.Color.White;
            this.GrdWarehouse.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdWarehouse.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdWarehouse.ColumnHeadersHeight = 40;
            this.GrdWarehouse.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdWarehouse.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.WorkCenterCategoryCode,
            this.WorkCenterCategoryName,
            this.Column3,
            this.Column4});
            this.GrdWarehouse.GridColor = System.Drawing.Color.Black;
            this.GrdWarehouse.Location = new System.Drawing.Point(64, 64);
            this.GrdWarehouse.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrdWarehouse.Name = "GrdWarehouse";
            this.GrdWarehouse.RowHeadersWidth = 70;
            this.GrdWarehouse.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdWarehouse.RowsDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdWarehouse.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdWarehouse.Size = new System.Drawing.Size(574, 175);
            this.GrdWarehouse.TabIndex = 2;
            this.GrdWarehouse.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdWarehouse_CellContentClick_1);
            // 
            // WorkCenterCategoryCode
            // 
            this.WorkCenterCategoryCode.HeaderText = "WorkCenter Category Code";
            this.WorkCenterCategoryCode.Name = "WorkCenterCategoryCode";
            this.WorkCenterCategoryCode.ReadOnly = true;
            this.WorkCenterCategoryCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.WorkCenterCategoryCode.Width = 200;
            // 
            // WorkCenterCategoryName
            // 
            this.WorkCenterCategoryName.HeaderText = "WorkCenter Category Name";
            this.WorkCenterCategoryName.Name = "WorkCenterCategoryName";
            this.WorkCenterCategoryName.ReadOnly = true;
            this.WorkCenterCategoryName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.WorkCenterCategoryName.Width = 200;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Edit";
            this.Column3.Image = ((System.Drawing.Image)(resources.GetObject("Column3.Image")));
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.Width = 50;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Delete";
            this.Column4.Image = ((System.Drawing.Image)(resources.GetObject("Column4.Image")));
            this.Column4.Name = "Column4";
            this.Column4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column4.Width = 50;
            // 
            // TxtSUOMCode
            // 
            this.TxtSUOMCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSUOMCode.Location = new System.Drawing.Point(180, 24);
            this.TxtSUOMCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtSUOMCode.Name = "TxtSUOMCode";
            this.TxtSUOMCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSUOMCode.TabIndex = 0;
            this.TxtSUOMCode.Tag = "";
            this.TxtSUOMCode.TextChanged += new System.EventHandler(this.TxtSUOMCode_TextChanged);
            this.TxtSUOMCode.DoubleClick += new System.EventHandler(this.TxtSUOMCode_DoubleClick);
            this.TxtSUOMCode.Enter += new System.EventHandler(this.TxtSUOMCode_Enter);
            this.TxtSUOMCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSUOMCode_KeyDown);
            this.TxtSUOMCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSUOMCode_KeyPress);
            this.TxtSUOMCode.Leave += new System.EventHandler(this.TxtSUOMCode_Leave);
            // 
            // LblSUOMCode
            // 
            this.LblSUOMCode.AutoSize = true;
            this.LblSUOMCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSUOMCode.Location = new System.Drawing.Point(18, 27);
            this.LblSUOMCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSUOMCode.Name = "LblSUOMCode";
            this.LblSUOMCode.Size = new System.Drawing.Size(160, 15);
            this.LblSUOMCode.TabIndex = 3;
            this.LblSUOMCode.Text = "WorkCenter Category Code :";
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "UOM Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "UOM Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 150;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 50;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 50;
            // 
            // FrmWorkCenter
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(717, 362);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmWorkCenter";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Work Center Category";
            this.Activated += new System.EventHandler(this.FrmUOM_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmUOM_FormClosing);
            this.Load += new System.EventHandler(this.FrmWareHouse_Load_1);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmUOM_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdWarehouse)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.TextBox TxtUOMName;
        private System.Windows.Forms.Label LblUOMName;
        private System.Windows.Forms.TextBox TxtUOMCode;
        private System.Windows.Forms.Label LblUOMCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.TextBox TxtSUOMCode;
        private System.Windows.Forms.Label LblSUOMCode;
        private System.Windows.Forms.DataGridView GrdWarehouse;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterCategoryCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn WorkCenterCategoryName;
        private System.Windows.Forms.DataGridViewImageColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn Column4;
    }
}