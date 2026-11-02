namespace SWOT_MFG
{
    partial class FrmGrade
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGrade));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblStandardCode = new System.Windows.Forms.Label();
            this.LblGradeCode = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtStandardCode = new System.Windows.Forms.TextBox();
            this.TxtGradeCode = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtGradeName = new System.Windows.Forms.TextBox();
            this.LblGradeName = new System.Windows.Forms.Label();
            this.TxtStandardName = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.TxtSGradeCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GrdGrade = new SWOT_MFG.DataGridViewEx();
            this.StandardCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.StandardName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GradeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GradeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrade)).BeginInit();
            this.SuspendLayout();
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(574, 142);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblStandardCode
            // 
            this.LblStandardCode.AutoSize = true;
            this.LblStandardCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStandardCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblStandardCode.Location = new System.Drawing.Point(47, 28);
            this.LblStandardCode.Name = "LblStandardCode";
            this.LblStandardCode.Size = new System.Drawing.Size(63, 15);
            this.LblStandardCode.TabIndex = 4;
            this.LblStandardCode.Text = "Standard :";
            // 
            // LblGradeCode
            // 
            this.LblGradeCode.AutoSize = true;
            this.LblGradeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGradeCode.Location = new System.Drawing.Point(31, 58);
            this.LblGradeCode.Name = "LblGradeCode";
            this.LblGradeCode.Size = new System.Drawing.Size(79, 15);
            this.LblGradeCode.TabIndex = 6;
            this.LblGradeCode.Text = "Grade Code :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(370, 129);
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
            this.BtnSubmit.Location = new System.Drawing.Point(270, 129);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtStandardCode
            // 
            this.TxtStandardCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtStandardCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStandardCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStandardCode.Location = new System.Drawing.Point(132, 28);
            this.TxtStandardCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtStandardCode.MaxLength = 50;
            this.TxtStandardCode.Name = "TxtStandardCode";
            this.TxtStandardCode.Size = new System.Drawing.Size(77, 21);
            this.TxtStandardCode.TabIndex = 0;
            this.TxtStandardCode.Tag = "S Standard Code";
            this.TxtStandardCode.DoubleClick += new System.EventHandler(this.TxtStandardCode_DoubleClick);
            this.TxtStandardCode.Enter += new System.EventHandler(this.TxtStandardCode_Enter);
            this.TxtStandardCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtStandardCode_KeyDown_1);
            this.TxtStandardCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStandardCode_KeyPress_1);
            this.TxtStandardCode.Leave += new System.EventHandler(this.TxtStandardCode_Leave);
            // 
            // TxtGradeCode
            // 
            this.TxtGradeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGradeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGradeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGradeCode.Location = new System.Drawing.Point(132, 58);
            this.TxtGradeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGradeCode.MaxLength = 100;
            this.TxtGradeCode.Name = "TxtGradeCode";
            this.TxtGradeCode.ReadOnly = true;
            this.TxtGradeCode.Size = new System.Drawing.Size(121, 21);
            this.TxtGradeCode.TabIndex = 1;
            this.TxtGradeCode.Tag = "S Grade Code";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(365, 31);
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
            this.BtnShowAll.Location = new System.Drawing.Point(581, 23);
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
            this.LblHelp.Location = new System.Drawing.Point(314, 33);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtGradeName);
            this.GrpAdd.Controls.Add(this.LblGradeName);
            this.GrpAdd.Controls.Add(this.TxtStandardName);
            this.GrpAdd.Controls.Add(this.LblStandardCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtStandardCode);
            this.GrpAdd.Controls.Add(this.TxtGradeCode);
            this.GrpAdd.Controls.Add(this.LblGradeCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(6, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(722, 174);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(363, 94);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 13;
            this.label3.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(383, 31);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(105, 15);
            this.label2.TabIndex = 12;
            this.label2.Text = "Press F1 For Help";
            this.label2.Visible = false;
            // 
            // TxtGradeName
            // 
            this.TxtGradeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtGradeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGradeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGradeName.Location = new System.Drawing.Point(132, 91);
            this.TxtGradeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtGradeName.MaxLength = 100;
            this.TxtGradeName.Name = "TxtGradeName";
            this.TxtGradeName.Size = new System.Drawing.Size(226, 21);
            this.TxtGradeName.TabIndex = 10;
            this.TxtGradeName.Tag = "S Grade Name";
            this.TxtGradeName.Validated += new System.EventHandler(this.TxtGradeName_Validated);
            // 
            // LblGradeName
            // 
            this.LblGradeName.AutoSize = true;
            this.LblGradeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGradeName.Location = new System.Drawing.Point(26, 91);
            this.LblGradeName.Name = "LblGradeName";
            this.LblGradeName.Size = new System.Drawing.Size(84, 15);
            this.LblGradeName.TabIndex = 11;
            this.LblGradeName.Text = "Grade Name :";
            // 
            // TxtStandardName
            // 
            this.TxtStandardName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtStandardName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStandardName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStandardName.Location = new System.Drawing.Point(208, 28);
            this.TxtStandardName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtStandardName.MaxLength = 50;
            this.TxtStandardName.Name = "TxtStandardName";
            this.TxtStandardName.ReadOnly = true;
            this.TxtStandardName.Size = new System.Drawing.Size(150, 21);
            this.TxtStandardName.TabIndex = 9;
            this.TxtStandardName.Tag = "S Standard Name";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.TxtSGradeCode);
            this.GrpEdit.Controls.Add(this.label1);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdGrade);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(6, 180);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(722, 346);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // TxtSGradeCode
            // 
            this.TxtSGradeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSGradeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSGradeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSGradeCode.Location = new System.Drawing.Point(135, 31);
            this.TxtSGradeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSGradeCode.MaxLength = 100;
            this.TxtSGradeCode.Name = "TxtSGradeCode";
            this.TxtSGradeCode.ReadOnly = true;
            this.TxtSGradeCode.Size = new System.Drawing.Size(121, 21);
            this.TxtSGradeCode.TabIndex = 7;
            this.TxtSGradeCode.Tag = "";
            this.TxtSGradeCode.TextChanged += new System.EventHandler(this.TxtSGradeCode_TextChanged);
            this.TxtSGradeCode.DoubleClick += new System.EventHandler(this.TxtSGradeCode_DoubleClick);
            this.TxtSGradeCode.Enter += new System.EventHandler(this.TxtSGradeCode_Enter);
            this.TxtSGradeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSGradeCode_KeyDown);
            this.TxtSGradeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSGradeCode_KeyPress);
            this.TxtSGradeCode.Leave += new System.EventHandler(this.TxtSGradeCode_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(50, 33);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(79, 15);
            this.label1.TabIndex = 8;
            this.label1.Text = "Grade Code :";
            // 
            // GrdGrade
            // 
            this.GrdGrade.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdGrade.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdGrade.ColumnHeadersHeight = 40;
            this.GrdGrade.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdGrade.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.StandardCode,
            this.StandardName,
            this.GradeCode,
            this.GradeName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdGrade.GridColor = System.Drawing.Color.Black;
            this.GrdGrade.Location = new System.Drawing.Point(12, 71);
            this.GrdGrade.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdGrade.Name = "GrdGrade";
            this.GrdGrade.RowHeadersWidth = 70;
            this.GrdGrade.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdGrade.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdGrade.Size = new System.Drawing.Size(704, 294);
            this.GrdGrade.TabIndex = 1;
            this.GrdGrade.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDeprtment_CellContentClick);
            this.GrdGrade.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdGrade_RowsAdded_1);
            this.GrdGrade.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdGrade_RowsRemoved_1);
            // 
            // StandardCode
            // 
            this.StandardCode.FillWeight = 118.3432F;
            this.StandardCode.HeaderText = "Standard Code";
            this.StandardCode.Name = "StandardCode";
            this.StandardCode.ReadOnly = true;
            this.StandardCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.StandardCode.Width = 60;
            // 
            // StandardName
            // 
            this.StandardName.HeaderText = "Standard Name";
            this.StandardName.Name = "StandardName";
            this.StandardName.ReadOnly = true;
            // 
            // GradeCode
            // 
            this.GradeCode.FillWeight = 179.9384F;
            this.GradeCode.HeaderText = "Grade Code";
            this.GradeCode.Name = "GradeCode";
            this.GradeCode.ReadOnly = true;
            this.GradeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.GradeCode.Width = 130;
            // 
            // GradeName
            // 
            this.GradeName.HeaderText = "Grade Name";
            this.GradeName.Name = "GradeName";
            this.GradeName.ReadOnly = true;
            this.GradeName.Width = 150;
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
            // FrmGrade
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
            this.Name = "FrmGrade";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Grade";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmGrade_FormClosing);
            this.Load += new System.EventHandler(this.FrmGrade_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDepartment_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrade)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblStandardCode;
        private System.Windows.Forms.TextBox TxtStandardCode;
        private System.Windows.Forms.Label LblGradeCode;
        private System.Windows.Forms.TextBox TxtGradeCode;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdGrade;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.TextBox TxtGradeName;
        private System.Windows.Forms.Label LblGradeName;
        private System.Windows.Forms.TextBox TxtStandardName;
        private System.Windows.Forms.TextBox TxtSGradeCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DataGridViewTextBoxColumn StandardCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn StandardName;
        private System.Windows.Forms.DataGridViewTextBoxColumn GradeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn GradeName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}