namespace SWOT_MFG
{
    partial class FrmColor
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmColor));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblStateCode = new System.Windows.Forms.Label();
            this.LblStateName = new System.Windows.Forms.Label();
            this.TxtColorCode = new System.Windows.Forms.TextBox();
            this.TxtColorName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblSStateCode = new System.Windows.Forms.Label();
            this.TxtSColorCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblShortName = new System.Windows.Forms.Label();
            this.TxtDescription = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdColor = new SWOT_MFG.DataGridViewEx();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdColor)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(457, 108);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(113, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(575, 25);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblStateCode
            // 
            this.LblStateCode.AutoSize = true;
            this.LblStateCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStateCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblStateCode.Location = new System.Drawing.Point(21, 22);
            this.LblStateCode.Name = "LblStateCode";
            this.LblStateCode.Size = new System.Drawing.Size(74, 15);
            this.LblStateCode.TabIndex = 4;
            this.LblStateCode.Text = "Color Code :";
            // 
            // LblStateName
            // 
            this.LblStateName.AutoSize = true;
            this.LblStateName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStateName.Location = new System.Drawing.Point(249, 22);
            this.LblStateName.Name = "LblStateName";
            this.LblStateName.Size = new System.Drawing.Size(79, 15);
            this.LblStateName.TabIndex = 6;
            this.LblStateName.Text = "Color Name :";
            // 
            // TxtColorCode
            // 
            this.TxtColorCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtColorCode.Enabled = false;
            this.TxtColorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtColorCode.Location = new System.Drawing.Point(97, 21);
            this.TxtColorCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtColorCode.MaxLength = 50;
            this.TxtColorCode.Name = "TxtColorCode";
            this.TxtColorCode.ReadOnly = true;
            this.TxtColorCode.Size = new System.Drawing.Size(110, 21);
            this.TxtColorCode.TabIndex = 0;
            this.TxtColorCode.Tag = "S State Code";
            this.TxtColorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtStateCode_KeyDown);
            this.TxtColorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStateCode_KeyPress);
            this.TxtColorCode.Validated += new System.EventHandler(this.TxtStateCode_Validated);
            // 
            // TxtColorName
            // 
            this.TxtColorName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtColorName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtColorName.Location = new System.Drawing.Point(330, 21);
            this.TxtColorName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtColorName.MaxLength = 500;
            this.TxtColorName.Name = "TxtColorName";
            this.TxtColorName.Size = new System.Drawing.Size(240, 21);
            this.TxtColorName.TabIndex = 1;
            this.TxtColorName.Tag = "S State Name";
            this.TxtColorName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStateName_KeyPress);
            this.TxtColorName.Validated += new System.EventHandler(this.TxtStateName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(210, 24);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // LblSStateCode
            // 
            this.LblSStateCode.AutoSize = true;
            this.LblSStateCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSStateCode.Location = new System.Drawing.Point(21, 19);
            this.LblSStateCode.Name = "LblSStateCode";
            this.LblSStateCode.Size = new System.Drawing.Size(74, 15);
            this.LblSStateCode.TabIndex = 3;
            this.LblSStateCode.Text = "Color Code :";
            // 
            // TxtSColorCode
            // 
            this.TxtSColorCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSColorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSColorCode.Location = new System.Drawing.Point(97, 18);
            this.TxtSColorCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSColorCode.MaxLength = 50;
            this.TxtSColorCode.Name = "TxtSColorCode";
            this.TxtSColorCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSColorCode.TabIndex = 0;
            this.TxtSColorCode.Tag = "";
            this.TxtSColorCode.TextChanged += new System.EventHandler(this.TxtSStateCode_TextChanged);
            this.TxtSColorCode.DoubleClick += new System.EventHandler(this.TxtSStateCode_DoubleClick);
            this.TxtSColorCode.Enter += new System.EventHandler(this.TxtSStateCode_Enter);
            this.TxtSColorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSStateCode_KeyDown);
            this.TxtSColorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSStateCode_KeyPress);
            this.TxtSColorCode.Leave += new System.EventHandler(this.TxtSStateCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(209, 21);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.LblShortName);
            this.GrpAdd.Controls.Add(this.TxtDescription);
            this.GrpAdd.Controls.Add(this.LblStateCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtColorCode);
            this.GrpAdd.Controls.Add(this.TxtColorName);
            this.GrpAdd.Controls.Add(this.LblStateName);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(601, 134);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(210, 53);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 11;
            this.label2.Text = "*";
            // 
            // LblShortName
            // 
            this.LblShortName.AutoSize = true;
            this.LblShortName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShortName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblShortName.Location = new System.Drawing.Point(19, 51);
            this.LblShortName.Name = "LblShortName";
            this.LblShortName.Size = new System.Drawing.Size(75, 15);
            this.LblShortName.TabIndex = 10;
            this.LblShortName.Text = "Description :";
            // 
            // TxtDescription
            // 
            this.TxtDescription.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDescription.Location = new System.Drawing.Point(97, 50);
            this.TxtDescription.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDescription.MaxLength = 5;
            this.TxtDescription.Name = "TxtDescription";
            this.TxtDescription.Size = new System.Drawing.Size(110, 21);
            this.TxtDescription.TabIndex = 2;
            this.TxtDescription.Tag = "S Description";
            this.TxtDescription.TextChanged += new System.EventHandler(this.TxtShortName_TextChanged);
            this.TxtDescription.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtShortName_KeyPress);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(200, 89);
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
            this.BtnCancel.Location = new System.Drawing.Point(300, 89);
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
            this.GrpEdit.Controls.Add(this.LblSStateCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdColor);
            this.GrpEdit.Controls.Add(this.TxtSColorCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(4, 141);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(601, 282);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdColor
            // 
            this.GrdColor.BackgroundColor = System.Drawing.Color.White;
            this.GrdColor.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdColor.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdColor.ColumnHeadersHeight = 40;
            this.GrdColor.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdColor.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdColor.GridColor = System.Drawing.Color.Black;
            this.GrdColor.Location = new System.Drawing.Point(9, 50);
            this.GrdColor.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdColor.Name = "GrdColor";
            this.GrdColor.RowHeadersWidth = 70;
            this.GrdColor.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdColor.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdColor.Size = new System.Drawing.Size(583, 224);
            this.GrdColor.TabIndex = 1;
            this.GrdColor.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdState_CellContentClick);
            this.GrdColor.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdState_RowsAdded);
            this.GrdColor.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdState_RowsRemoved);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(421, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 1;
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
            // DepartmentCode
            // 
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Color Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DepartmentName
            // 
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Color Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.FillWeight = 44.44698F;
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.ReadOnly = true;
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
            this.GrdDelete.ReadOnly = true;
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // FrmColor
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(611, 429);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmColor";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Color";
            this.Activated += new System.EventHandler(this.FrmState_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmState_FormClosing);
            this.Load += new System.EventHandler(this.FrmState_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmState_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdColor)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblStateCode;
        private System.Windows.Forms.TextBox TxtColorCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblStateName;
        private System.Windows.Forms.TextBox TxtColorName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSStateCode;
        private System.Windows.Forms.TextBox TxtSColorCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdColor;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblShortName;
        private System.Windows.Forms.TextBox TxtDescription;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}