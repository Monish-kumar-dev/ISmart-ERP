namespace SWOT_MFG
{
    partial class FrmMacCategory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMacCategory));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblProdName = new System.Windows.Forms.Label();
            this.LblProdcd = new System.Windows.Forms.Label();
            this.TxtCatCode = new System.Windows.Forms.TextBox();
            this.TxtCatName = new System.Windows.Forms.TextBox();
            this.lbls1 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.lblmantory = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.LblSCategoryCode = new System.Windows.Forms.Label();
            this.TxtSCategoryCode = new System.Windows.Forms.TextBox();
            this.GrdMachCategory = new System.Windows.Forms.DataGridView();
            this.dataGridViewTextBoxColumn9 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn10 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.lblhelp = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMachCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // LblProdName
            // 
            this.LblProdName.AutoSize = true;
            this.LblProdName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblProdName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblProdName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProdName.ForeColor = System.Drawing.Color.Black;
            this.LblProdName.Location = new System.Drawing.Point(259, 24);
            this.LblProdName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblProdName.Name = "LblProdName";
            this.LblProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblProdName.Size = new System.Drawing.Size(98, 15);
            this.LblProdName.TabIndex = 10;
            this.LblProdName.Text = "Category Name :\r\n";
            // 
            // LblProdcd
            // 
            this.LblProdcd.AutoSize = true;
            this.LblProdcd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblProdcd.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblProdcd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblProdcd.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblProdcd.Location = new System.Drawing.Point(7, 23);
            this.LblProdcd.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblProdcd.Name = "LblProdcd";
            this.LblProdcd.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblProdcd.Size = new System.Drawing.Size(93, 15);
            this.LblProdcd.TabIndex = 11;
            this.LblProdcd.Text = "Category Code :";
            // 
            // TxtCatCode
            // 
            this.TxtCatCode.AcceptsReturn = true;
            this.TxtCatCode.BackColor = System.Drawing.Color.White;
            this.TxtCatCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCatCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatCode.ForeColor = System.Drawing.Color.Black;
            this.TxtCatCode.Location = new System.Drawing.Point(102, 19);
            this.TxtCatCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCatCode.MaxLength = 50;
            this.TxtCatCode.Name = "TxtCatCode";
            this.TxtCatCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCatCode.Size = new System.Drawing.Size(110, 21);
            this.TxtCatCode.TabIndex = 0;
            this.TxtCatCode.Tag = "S Category Code";
            this.TxtCatCode.Enter += new System.EventHandler(this.TxtCatCode_Enter);
            this.TxtCatCode.Validated += new System.EventHandler(this.TxtCatCode_Validated);
            // 
            // TxtCatName
            // 
            this.TxtCatName.AcceptsReturn = true;
            this.TxtCatName.BackColor = System.Drawing.Color.White;
            this.TxtCatName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCatName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCatName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatName.ForeColor = System.Drawing.Color.Black;
            this.TxtCatName.Location = new System.Drawing.Point(358, 20);
            this.TxtCatName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtCatName.MaxLength = 100;
            this.TxtCatName.Name = "TxtCatName";
            this.TxtCatName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCatName.Size = new System.Drawing.Size(200, 22);
            this.TxtCatName.TabIndex = 1;
            this.TxtCatName.Tag = "S Category Name";
            // 
            // lbls1
            // 
            this.lbls1.AutoSize = true;
            this.lbls1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls1.ForeColor = System.Drawing.Color.Blue;
            this.lbls1.Location = new System.Drawing.Point(216, 24);
            this.lbls1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lbls1.Name = "lbls1";
            this.lbls1.Size = new System.Drawing.Size(13, 15);
            this.lbls1.TabIndex = 29;
            this.lbls1.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(561, 23);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(13, 15);
            this.label1.TabIndex = 32;
            this.label1.Text = "*";
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.lbls1);
            this.GrpAdd.Controls.Add(this.lblmantory);
            this.GrpAdd.Controls.Add(this.TxtCatName);
            this.GrpAdd.Controls.Add(this.LblProdcd);
            this.GrpAdd.Controls.Add(this.LblProdName);
            this.GrpAdd.Controls.Add(this.TxtCatCode);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.ForeColor = System.Drawing.Color.Black;
            this.GrpAdd.Location = new System.Drawing.Point(4, -2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(595, 90);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(294, 52);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(90, 32);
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
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(204, 52);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // lblmantory
            // 
            this.lblmantory.AutoSize = true;
            this.lblmantory.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblmantory.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblmantory.ForeColor = System.Drawing.Color.Blue;
            this.lblmantory.Location = new System.Drawing.Point(441, 64);
            this.lblmantory.Name = "lblmantory";
            this.lblmantory.Size = new System.Drawing.Size(113, 15);
            this.lblmantory.TabIndex = 6;
            this.lblmantory.Text = "* Mandatory Fields";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSCategoryCode);
            this.GrpEdit.Controls.Add(this.TxtSCategoryCode);
            this.GrpEdit.Controls.Add(this.GrdMachCategory);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.lblhelp);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(64)))), ((int)(((byte)(64)))), ((int)(((byte)(64)))));
            this.GrpEdit.Location = new System.Drawing.Point(4, 89);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(594, 382);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // LblSCategoryCode
            // 
            this.LblSCategoryCode.AutoSize = true;
            this.LblSCategoryCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSCategoryCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCategoryCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSCategoryCode.Location = new System.Drawing.Point(14, 25);
            this.LblSCategoryCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSCategoryCode.Name = "LblSCategoryCode";
            this.LblSCategoryCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSCategoryCode.Size = new System.Drawing.Size(93, 15);
            this.LblSCategoryCode.TabIndex = 24;
            this.LblSCategoryCode.Text = "Category Code :";
            // 
            // TxtSCategoryCode
            // 
            this.TxtSCategoryCode.AcceptsReturn = true;
            this.TxtSCategoryCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCategoryCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCategoryCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSCategoryCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCategoryCode.ForeColor = System.Drawing.Color.Black;
            this.TxtSCategoryCode.Location = new System.Drawing.Point(108, 21);
            this.TxtSCategoryCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSCategoryCode.MaxLength = 50;
            this.TxtSCategoryCode.Name = "TxtSCategoryCode";
            this.TxtSCategoryCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSCategoryCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSCategoryCode.TabIndex = 0;
            this.TxtSCategoryCode.Tag = "";
            this.TxtSCategoryCode.TextChanged += new System.EventHandler(this.TxtSCategoryCode_TextChanged);
            this.TxtSCategoryCode.DoubleClick += new System.EventHandler(this.TxtSCategoryCode_DoubleClick);
            this.TxtSCategoryCode.Enter += new System.EventHandler(this.TxtSCategoryCode_Enter);
            this.TxtSCategoryCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCategoryCode_KeyDown);
            this.TxtSCategoryCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCategoryCode_KeyPress);
            this.TxtSCategoryCode.Leave += new System.EventHandler(this.TxtSCategoryCode_Leave);
            // 
            // GrdMachCategory
            // 
            this.GrdMachCategory.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdMachCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdMachCategory.ColumnHeadersHeight = 40;
            this.GrdMachCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdMachCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn9,
            this.dataGridViewTextBoxColumn10,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdMachCategory.GridColor = System.Drawing.Color.Black;
            this.GrdMachCategory.Location = new System.Drawing.Point(16, 52);
            this.GrdMachCategory.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrdMachCategory.Name = "GrdMachCategory";
            this.GrdMachCategory.RowHeadersWidth = 70;
            this.GrdMachCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdMachCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdMachCategory.Size = new System.Drawing.Size(575, 320);
            this.GrdMachCategory.TabIndex = 2;
            this.GrdMachCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdMachCategory_CellContentClick);
            this.GrdMachCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdMachCategory_RowsAdded);
            this.GrdMachCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdMachCategory_RowsRemoved);
            // 
            // dataGridViewTextBoxColumn9
            // 
            dataGridViewCellStyle2.ForeColor = System.Drawing.Color.Black;
            this.dataGridViewTextBoxColumn9.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn9.HeaderText = "Category Code";
            this.dataGridViewTextBoxColumn9.Name = "dataGridViewTextBoxColumn9";
            this.dataGridViewTextBoxColumn9.ReadOnly = true;
            this.dataGridViewTextBoxColumn9.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn9.Width = 140;
            // 
            // dataGridViewTextBoxColumn10
            // 
            dataGridViewCellStyle3.ForeColor = System.Drawing.Color.Black;
            this.dataGridViewTextBoxColumn10.DefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTextBoxColumn10.HeaderText = "Category Name";
            this.dataGridViewTextBoxColumn10.Name = "dataGridViewTextBoxColumn10";
            this.dataGridViewTextBoxColumn10.ReadOnly = true;
            this.dataGridViewTextBoxColumn10.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn10.Width = 180;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn1.Width = 80;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewImageColumn2.Width = 80;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(469, 16);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 32);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(222, 25);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(105, 15);
            this.lblhelp.TabIndex = 12;
            this.lblhelp.Text = "Press F1 For Help";
            this.lblhelp.Visible = false;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Category Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Category Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 200;
            // 
            // FrmMacCategory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(602, 472);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMacCategory";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Machine  Category";
            this.Activated += new System.EventHandler(this.FrmMacCategory_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMacCategory_FormClosing);
            this.Load += new System.EventHandler(this.FrmMachCat_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmMacCategory_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMachCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.Label LblProdName;
        public System.Windows.Forms.Label LblProdcd;
        public System.Windows.Forms.TextBox TxtCatCode;
        public System.Windows.Forms.TextBox TxtCatName;
        private System.Windows.Forms.Label lbls1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label lblmantory;
        private System.Windows.Forms.GroupBox GrpEdit;
        public System.Windows.Forms.Label LblSCategoryCode;
        public System.Windows.Forms.TextBox TxtSCategoryCode;
        private System.Windows.Forms.DataGridView GrdMachCategory;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn9;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn10;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
    }
}