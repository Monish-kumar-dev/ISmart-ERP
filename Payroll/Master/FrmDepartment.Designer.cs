namespace SWOT_MFG
{
    partial class FrmDepartment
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDepartment));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblDepartmentCode = new System.Windows.Forms.Label();
            this.LblDepartmentName = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtDepartmentCode = new System.Windows.Forms.TextBox();
            this.TxtDepartmentName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDepartmentCode = new System.Windows.Forms.Label();
            this.TxtSDepartmentCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.lblDivision = new System.Windows.Forms.Label();
            this.CmbDivision = new System.Windows.Forms.ComboBox();
            this.txtDivsionCode = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdDeprtment = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Division = new System.Windows.Forms.DataGridViewTextBoxColumn();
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
            this.LblMandatory.Location = new System.Drawing.Point(574, 105);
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
            this.LblS2.Location = new System.Drawing.Point(693, 28);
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
            this.LblDepartmentCode.Location = new System.Drawing.Point(17, 28);
            this.LblDepartmentCode.Name = "LblDepartmentCode";
            this.LblDepartmentCode.Size = new System.Drawing.Size(110, 15);
            this.LblDepartmentCode.TabIndex = 4;
            this.LblDepartmentCode.Text = "Department Code :";
            // 
            // LblDepartmentName
            // 
            this.LblDepartmentName.AutoSize = true;
            this.LblDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentName.Location = new System.Drawing.Point(397, 28);
            this.LblDepartmentName.Name = "LblDepartmentName";
            this.LblDepartmentName.Size = new System.Drawing.Size(115, 15);
            this.LblDepartmentName.TabIndex = 6;
            this.LblDepartmentName.Text = "Department Name :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(370, 92);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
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
            this.BtnSubmit.Location = new System.Drawing.Point(270, 92);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtDepartmentCode
            // 
            this.TxtDepartmentCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDepartmentCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepartmentCode.Location = new System.Drawing.Point(131, 28);
            this.TxtDepartmentCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDepartmentCode.MaxLength = 50;
            this.TxtDepartmentCode.Name = "TxtDepartmentCode";
            this.TxtDepartmentCode.ReadOnly = true;
            this.TxtDepartmentCode.Size = new System.Drawing.Size(133, 21);
            this.TxtDepartmentCode.TabIndex = 0;
            this.TxtDepartmentCode.Tag = "S Department Code";
            this.TxtDepartmentCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDepartmentCode_KeyDown);
            this.TxtDepartmentCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDepartmentCode_KeyPress);
            this.TxtDepartmentCode.Validated += new System.EventHandler(this.TxtDepartmentCode_Validated);
            // 
            // TxtDepartmentName
            // 
            this.TxtDepartmentName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDepartmentName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDepartmentName.Location = new System.Drawing.Point(515, 28);
            this.TxtDepartmentName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDepartmentName.MaxLength = 100;
            this.TxtDepartmentName.Name = "TxtDepartmentName";
            this.TxtDepartmentName.Size = new System.Drawing.Size(175, 21);
            this.TxtDepartmentName.TabIndex = 1;
            this.TxtDepartmentName.Tag = "S Department Name";
            this.TxtDepartmentName.Validated += new System.EventHandler(this.TxtDepartmentName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(270, 31);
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
            this.BtnShowAll.Location = new System.Drawing.Point(561, 14);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSDepartmentCode
            // 
            this.LblSDepartmentCode.AutoSize = true;
            this.LblSDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDepartmentCode.Location = new System.Drawing.Point(41, 24);
            this.LblSDepartmentCode.Name = "LblSDepartmentCode";
            this.LblSDepartmentCode.Size = new System.Drawing.Size(110, 15);
            this.LblSDepartmentCode.TabIndex = 3;
            this.LblSDepartmentCode.Text = "Department Code :";
            // 
            // TxtSDepartmentCode
            // 
            this.TxtSDepartmentCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSDepartmentCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSDepartmentCode.Location = new System.Drawing.Point(155, 22);
            this.TxtSDepartmentCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSDepartmentCode.MaxLength = 50;
            this.TxtSDepartmentCode.Name = "TxtSDepartmentCode";
            this.TxtSDepartmentCode.Size = new System.Drawing.Size(134, 21);
            this.TxtSDepartmentCode.TabIndex = 0;
            this.TxtSDepartmentCode.Tag = "";
            this.TxtSDepartmentCode.TextChanged += new System.EventHandler(this.TxtSDepartmentCode_TextChanged);
            this.TxtSDepartmentCode.DoubleClick += new System.EventHandler(this.TxtSDepartmentCode_DoubleClick);
            this.TxtSDepartmentCode.Enter += new System.EventHandler(this.TxtSDepartmentCode_Enter);
            this.TxtSDepartmentCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSDepartmentCode_KeyDown);
            this.TxtSDepartmentCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDepartmentCode_KeyPress);
            this.TxtSDepartmentCode.Leave += new System.EventHandler(this.TxtSDepartmentCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(314, 24);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.lblDivision);
            this.GrpAdd.Controls.Add(this.CmbDivision);
            this.GrpAdd.Controls.Add(this.txtDivsionCode);
            this.GrpAdd.Controls.Add(this.LblDepartmentCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtDepartmentCode);
            this.GrpAdd.Controls.Add(this.TxtDepartmentName);
            this.GrpAdd.Controls.Add(this.LblDepartmentName);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(6, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(722, 135);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // lblDivision
            // 
            this.lblDivision.AutoSize = true;
            this.lblDivision.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblDivision.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblDivision.Location = new System.Drawing.Point(71, 58);
            this.lblDivision.Name = "lblDivision";
            this.lblDivision.Size = new System.Drawing.Size(56, 15);
            this.lblDivision.TabIndex = 18;
            this.lblDivision.Text = "Division :";
            // 
            // CmbDivision
            // 
            this.CmbDivision.BackColor = System.Drawing.Color.White;
            this.CmbDivision.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbDivision.FormattingEnabled = true;
            this.CmbDivision.Location = new System.Drawing.Point(131, 57);
            this.CmbDivision.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbDivision.Name = "CmbDivision";
            this.CmbDivision.Size = new System.Drawing.Size(133, 23);
            this.CmbDivision.Sorted = true;
            this.CmbDivision.TabIndex = 16;
            this.CmbDivision.Tag = "S Division Name";
            this.CmbDivision.SelectedIndexChanged += new System.EventHandler(this.CmbDivision_SelectedIndexChanged);
            this.CmbDivision.Enter += new System.EventHandler(this.CmbDivision_Enter);
            this.CmbDivision.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbDivision_KeyDown);
            this.CmbDivision.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbDivision_KeyPress);
            // 
            // txtDivsionCode
            // 
            this.txtDivsionCode.BackColor = System.Drawing.SystemColors.Window;
            this.txtDivsionCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDivsionCode.Location = new System.Drawing.Point(135, 56);
            this.txtDivsionCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtDivsionCode.MaxLength = 50;
            this.txtDivsionCode.Name = "txtDivsionCode";
            this.txtDivsionCode.Size = new System.Drawing.Size(110, 26);
            this.txtDivsionCode.TabIndex = 17;
            this.txtDivsionCode.Tag = "";
            this.txtDivsionCode.Visible = false;
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSDepartmentCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdDeprtment);
            this.GrpEdit.Controls.Add(this.TxtSDepartmentCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(6, 141);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(722, 385);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdDeprtment
            // 
            this.GrdDeprtment.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDeprtment.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdDeprtment.ColumnHeadersHeight = 40;
            this.GrdDeprtment.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdDeprtment.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.Division,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdDeprtment.GridColor = System.Drawing.Color.Black;
            this.GrdDeprtment.Location = new System.Drawing.Point(44, 52);
            this.GrdDeprtment.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdDeprtment.Name = "GrdDeprtment";
            this.GrdDeprtment.RowHeadersWidth = 55;
            this.GrdDeprtment.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdDeprtment.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdDeprtment.Size = new System.Drawing.Size(617, 319);
            this.GrdDeprtment.TabIndex = 1;
            this.GrdDeprtment.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDeprtment_CellContentClick);
            this.GrdDeprtment.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdDeprtment_RowsAdded);
            this.GrdDeprtment.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdDeprtment_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.DataPropertyName = "DepartmentCode";
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Department Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 80;
            // 
            // DepartmentName
            // 
            this.DepartmentName.DataPropertyName = "DepartmentName";
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Department Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 180;
            // 
            // Division
            // 
            this.Division.DataPropertyName = "DivisionName";
            this.Division.HeaderText = "Division Name";
            this.Division.Name = "Division";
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
            // FrmDepartment
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(734, 532);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDepartment";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Department Master";
            this.Activated += new System.EventHandler(this.FrmDepartment_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDepartment_FormClosing);
            this.Load += new System.EventHandler(this.FrmDepartment_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDepartment_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDeprtment)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDepartmentCode;
        private System.Windows.Forms.TextBox TxtDepartmentCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDepartmentName;
        private System.Windows.Forms.TextBox TxtDepartmentName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSDepartmentCode;
        private System.Windows.Forms.TextBox TxtSDepartmentCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdDeprtment;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label lblDivision;
        private System.Windows.Forms.ComboBox CmbDivision;
        private System.Windows.Forms.TextBox txtDivsionCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Division;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}