namespace SWOT_MFG
{
    partial class FrmSubGroup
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSubGroup));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblF1Help = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSubGroupHeadCode = new System.Windows.Forms.TextBox();
            this.TxtGroupHeadCode = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblDepartmentCode = new System.Windows.Forms.Label();
            this.LblDepartmentName = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtGroupHeadName = new System.Windows.Forms.TextBox();
            this.TxtSubGroupName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSDepartmentCode = new System.Windows.Forms.Label();
            this.TxtSSubGroupName = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrdSubGroup = new SWOT_MFG.DataGridViewEx();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSubGroup)).BeginInit();
            this.SuspendLayout();
            // 
            // LblF1Help
            // 
            this.LblF1Help.AutoSize = true;
            this.LblF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Help.Location = new System.Drawing.Point(296, 21);
            this.LblF1Help.Name = "LblF1Help";
            this.LblF1Help.Size = new System.Drawing.Size(105, 15);
            this.LblF1Help.TabIndex = 12;
            this.LblF1Help.Text = "Press F1 For Help";
            this.LblF1Help.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(207, 51);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(114, 18);
            this.label1.TabIndex = 11;
            this.label1.Text = "Sub Group Code :";
            this.label1.Visible = false;
            // 
            // TxtSubGroupHeadCode
            // 
            this.TxtSubGroupHeadCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubGroupHeadCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupHeadCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupHeadCode.Location = new System.Drawing.Point(168, 47);
            this.TxtSubGroupHeadCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubGroupHeadCode.MaxLength = 100;
            this.TxtSubGroupHeadCode.Name = "TxtSubGroupHeadCode";
            this.TxtSubGroupHeadCode.Size = new System.Drawing.Size(175, 21);
            this.TxtSubGroupHeadCode.TabIndex = 10;
            this.TxtSubGroupHeadCode.Tag = "";
            this.TxtSubGroupHeadCode.Visible = false;
            // 
            // TxtGroupHeadCode
            // 
            this.TxtGroupHeadCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGroupHeadCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGroupHeadCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroupHeadCode.Location = new System.Drawing.Point(168, 19);
            this.TxtGroupHeadCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGroupHeadCode.MaxLength = 50;
            this.TxtGroupHeadCode.Name = "TxtGroupHeadCode";
            this.TxtGroupHeadCode.Size = new System.Drawing.Size(90, 21);
            this.TxtGroupHeadCode.TabIndex = 9;
            this.TxtGroupHeadCode.Tag = "";
            this.TxtGroupHeadCode.Visible = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(460, 101);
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
            this.LblS2.Location = new System.Drawing.Point(346, 48);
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
            this.LblDepartmentCode.Location = new System.Drawing.Point(37, 20);
            this.LblDepartmentCode.Name = "LblDepartmentCode";
            this.LblDepartmentCode.Size = new System.Drawing.Size(128, 15);
            this.LblDepartmentCode.TabIndex = 4;
            this.LblDepartmentCode.Text = "Group Header Name :";
            // 
            // LblDepartmentName
            // 
            this.LblDepartmentName.AutoSize = true;
            this.LblDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepartmentName.Location = new System.Drawing.Point(56, 48);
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
            this.BtnCancel.Location = new System.Drawing.Point(310, 82);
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
            this.BtnSubmit.Location = new System.Drawing.Point(210, 82);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtGroupHeadName
            // 
            this.TxtGroupHeadName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGroupHeadName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGroupHeadName.Location = new System.Drawing.Point(168, 19);
            this.TxtGroupHeadName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGroupHeadName.MaxLength = 50;
            this.TxtGroupHeadName.Name = "TxtGroupHeadName";
            this.TxtGroupHeadName.Size = new System.Drawing.Size(110, 21);
            this.TxtGroupHeadName.TabIndex = 0;
            this.TxtGroupHeadName.Tag = "S Group Header Name";
            this.TxtGroupHeadName.DoubleClick += new System.EventHandler(this.TxtGroupHeadName_DoubleClick);
            this.TxtGroupHeadName.Enter += new System.EventHandler(this.TxtGroupHeadName_Enter);
            this.TxtGroupHeadName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGroupHeadName_KeyDown);
            this.TxtGroupHeadName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGroupHeadName_KeyPress);
            this.TxtGroupHeadName.Leave += new System.EventHandler(this.TxtGroupHeadName_Leave);
            // 
            // TxtSubGroupName
            // 
            this.TxtSubGroupName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubGroupName.Location = new System.Drawing.Point(168, 47);
            this.TxtSubGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubGroupName.MaxLength = 100;
            this.TxtSubGroupName.Name = "TxtSubGroupName";
            this.TxtSubGroupName.Size = new System.Drawing.Size(175, 21);
            this.TxtSubGroupName.TabIndex = 1;
            this.TxtSubGroupName.Tag = "S Sub Group Name";
            this.TxtSubGroupName.Enter += new System.EventHandler(this.TxtSubGroupName_Enter);
            this.TxtSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGroupName_KeyDown);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(281, 20);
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
            this.BtnShowAll.Location = new System.Drawing.Point(453, 14);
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
            this.LblSDepartmentCode.Location = new System.Drawing.Point(52, 19);
            this.LblSDepartmentCode.Name = "LblSDepartmentCode";
            this.LblSDepartmentCode.Size = new System.Drawing.Size(109, 15);
            this.LblSDepartmentCode.TabIndex = 3;
            this.LblSDepartmentCode.Text = "SubGroup Name  :";
            // 
            // TxtSSubGroupName
            // 
            this.TxtSSubGroupName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSubGroupName.Location = new System.Drawing.Point(164, 18);
            this.TxtSSubGroupName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSSubGroupName.MaxLength = 50;
            this.TxtSSubGroupName.Name = "TxtSSubGroupName";
            this.TxtSSubGroupName.Size = new System.Drawing.Size(110, 21);
            this.TxtSSubGroupName.TabIndex = 0;
            this.TxtSSubGroupName.Tag = "";
            this.TxtSSubGroupName.TextChanged += new System.EventHandler(this.TxtSSubGroupName_TextChanged);
            this.TxtSSubGroupName.DoubleClick += new System.EventHandler(this.TxtSSubGroupName_DoubleClick);
            this.TxtSSubGroupName.Enter += new System.EventHandler(this.TxtSSubGroupName_Enter);
            this.TxtSSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSubGroupName_KeyDown);
            this.TxtSSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSubGroupName_KeyPress);
            this.TxtSSubGroupName.Leave += new System.EventHandler(this.TxtSDepartmentCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(280, 20);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblF1Help);
            this.GrpAdd.Controls.Add(this.LblDepartmentCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtSubGroupName);
            this.GrpAdd.Controls.Add(this.TxtGroupHeadName);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblDepartmentName);
            this.GrpAdd.Controls.Add(this.TxtGroupHeadCode);
            this.GrpAdd.Controls.Add(this.TxtSubGroupHeadCode);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(7, -2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(583, 123);
            this.GrpAdd.TabIndex = 1;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.GrdSubGroup);
            this.GrpEdit.Controls.Add(this.LblSDepartmentCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSSubGroupName);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(7, 125);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(583, 292);
            this.GrpEdit.TabIndex = 2;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrdSubGroup
            // 
            this.GrdSubGroup.BackgroundColor = System.Drawing.Color.White;
            this.GrdSubGroup.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSubGroup.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdSubGroup.ColumnHeadersHeight = 40;
            this.GrdSubGroup.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSubGroup.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentName,
            this.DepartmentCode,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSubGroup.GridColor = System.Drawing.Color.Black;
            this.GrdSubGroup.Location = new System.Drawing.Point(12, 54);
            this.GrdSubGroup.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSubGroup.Name = "GrdSubGroup";
            this.GrdSubGroup.RowHeadersWidth = 70;
            this.GrdSubGroup.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSubGroup.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSubGroup.Size = new System.Drawing.Size(558, 224);
            this.GrdSubGroup.TabIndex = 1;
            this.GrdSubGroup.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSubGroup_CellContentClick);
            this.GrdSubGroup.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSubGroup_RowsAdded);
            this.GrdSubGroup.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSubGroup_RowsRemoved);
            // 
            // DepartmentName
            // 
            this.DepartmentName.HeaderText = "Sub Group Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 200;
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "Group Header Name";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 160;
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
            // FrmSubGroup
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(597, 424);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSubGroup";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Sub Group";
            this.Activated += new System.EventHandler(this.FrmSubGroup_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDepartment_FormClosing);
            this.Load += new System.EventHandler(this.FrmDepartment_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDepartment_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSubGroup)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblDepartmentCode;
        private System.Windows.Forms.TextBox TxtGroupHeadName;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDepartmentName;
        private System.Windows.Forms.TextBox TxtSubGroupName;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSDepartmentCode;
        private System.Windows.Forms.TextBox TxtSSubGroupName;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdSubGroup;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSubGroupHeadCode;
        private System.Windows.Forms.TextBox TxtGroupHeadCode;
        private System.Windows.Forms.Label LblF1Help;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}