namespace SWOT_MFG
{
    partial class FrmBusinessVertical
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBusinessVertical));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.LblCatCode = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtBusName = new System.Windows.Forms.TextBox();
            this.TxtBusCode = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblcatName = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.LblSDepartmentCode = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtSBusCode = new System.Windows.Forms.TextBox();
            this.GrdBusiness = new SWOT_MFG.DataGridViewEx();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBusiness)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblCatCode);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.TxtBusName);
            this.GrpAdd.Controls.Add(this.TxtBusCode);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblcatName);
            this.GrpAdd.Location = new System.Drawing.Point(12, 11);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(565, 119);
            this.GrpAdd.TabIndex = 3;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // LblCatCode
            // 
            this.LblCatCode.AutoSize = true;
            this.LblCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCatCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCatCode.Location = new System.Drawing.Point(33, 19);
            this.LblCatCode.Name = "LblCatCode";
            this.LblCatCode.Size = new System.Drawing.Size(138, 15);
            this.LblCatCode.TabIndex = 4;
            this.LblCatCode.Text = "Business Vertical Code :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(317, 18);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // TxtBusName
            // 
            this.TxtBusName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBusName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBusName.Location = new System.Drawing.Point(180, 44);
            this.TxtBusName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtBusName.MaxLength = 100;
            this.TxtBusName.Name = "TxtBusName";
            this.TxtBusName.Size = new System.Drawing.Size(203, 21);
            this.TxtBusName.TabIndex = 1;
            this.TxtBusName.Tag = "S Business Vertical Name ";
            // 
            // TxtBusCode
            // 
            this.TxtBusCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBusCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBusCode.Location = new System.Drawing.Point(181, 16);
            this.TxtBusCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtBusCode.MaxLength = 50;
            this.TxtBusCode.Name = "TxtBusCode";
            this.TxtBusCode.Size = new System.Drawing.Size(133, 21);
            this.TxtBusCode.TabIndex = 0;
            this.TxtBusCode.Tag = "S Business Vertical Code ";
            this.TxtBusCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBusCode_KeyDown);
            this.TxtBusCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBusCode_KeyPress);
            this.TxtBusCode.Validated += new System.EventHandler(this.TxtBusCode_Validated);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(406, 96);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(94, 13);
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
            this.LblS2.Location = new System.Drawing.Point(386, 48);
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
            this.LblcatName.Location = new System.Drawing.Point(28, 48);
            this.LblcatName.Name = "LblcatName";
            this.LblcatName.Size = new System.Drawing.Size(143, 15);
            this.LblcatName.TabIndex = 6;
            this.LblcatName.Text = "Business Vertical Name :";
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.GrdBusiness);
            this.GrpEdit.Controls.Add(this.LblSDepartmentCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSBusCode);
            this.GrpEdit.Location = new System.Drawing.Point(4, 151);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(574, 284);
            this.GrpEdit.TabIndex = 4;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // LblSDepartmentCode
            // 
            this.LblSDepartmentCode.AutoSize = true;
            this.LblSDepartmentCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDepartmentCode.Location = new System.Drawing.Point(24, 21);
            this.LblSDepartmentCode.Name = "LblSDepartmentCode";
            this.LblSDepartmentCode.Size = new System.Drawing.Size(138, 15);
            this.LblSDepartmentCode.TabIndex = 3;
            this.LblSDepartmentCode.Text = "Business Vertical Code :";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(395, 14);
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
            this.LblHelp.Location = new System.Drawing.Point(282, 21);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // TxtSBusCode
            // 
            this.TxtSBusCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSBusCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSBusCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSBusCode.Location = new System.Drawing.Point(168, 18);
            this.TxtSBusCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSBusCode.MaxLength = 50;
            this.TxtSBusCode.Name = "TxtSBusCode";
            this.TxtSBusCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSBusCode.TabIndex = 0;
            this.TxtSBusCode.Tag = "";
            this.TxtSBusCode.TextChanged += new System.EventHandler(this.TxtSBusCode_TextChanged);
            this.TxtSBusCode.DoubleClick += new System.EventHandler(this.TxtSBusCode_DoubleClick);
            this.TxtSBusCode.Enter += new System.EventHandler(this.TxtSBusCode_Enter);
            this.TxtSBusCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSBusCode_KeyDown);
            this.TxtSBusCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSBusCode_KeyPress);
            // 
            // GrdBusiness
            // 
            this.GrdBusiness.BackgroundColor = System.Drawing.Color.White;
            this.GrdBusiness.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdBusiness.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdBusiness.ColumnHeadersHeight = 40;
            this.GrdBusiness.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdBusiness.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentName,
            this.DepartmentCode,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdBusiness.GridColor = System.Drawing.Color.Black;
            this.GrdBusiness.Location = new System.Drawing.Point(7, 53);
            this.GrdBusiness.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdBusiness.Name = "GrdBusiness";
            this.GrdBusiness.RowHeadersWidth = 70;
            this.GrdBusiness.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdBusiness.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdBusiness.Size = new System.Drawing.Size(561, 222);
            this.GrdBusiness.StandardTab = true;
            this.GrdBusiness.TabIndex = 1;
            this.GrdBusiness.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdBusiness_CellContentClick);
            this.GrdBusiness.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdBusiness_RowsAdded);
            this.GrdBusiness.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdBusiness_RowsRemoved);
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
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // FrmBusinessVertical
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(580, 453);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Name = "FrmBusinessVertical";
            this.Tag = "Business Vertical";
            this.Text = "Business Vertical";
            this.Activated += new System.EventHandler(this.FrmBusinessVertical_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmBusinessVertical_FormClosing);
            this.Load += new System.EventHandler(this.FrmBusinessVertical_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmBusinessVertical_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBusiness)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label LblCatCode;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtBusName;
        private System.Windows.Forms.TextBox TxtBusCode;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblcatName;
        private System.Windows.Forms.GroupBox GrpEdit;
        private SWOT_MFG.DataGridViewEx GrdBusiness;
        private System.Windows.Forms.Label LblSDepartmentCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtSBusCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}