namespace SWOT_MFG
{
    partial class AccountCategory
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(AccountCategory));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbCtrlAccountCategory = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrpFalls = new System.Windows.Forms.GroupBox();
            this.listCategory = new System.Windows.Forms.ListBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtGroup1 = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.lblFallsunderName = new System.Windows.Forms.Label();
            this.LblMainCategory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.txtFallsUnderName = new System.Windows.Forms.TextBox();
            this.txtMainCategoryName = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdAccCategory = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Code = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.lblFallsUnder = new System.Windows.Forms.Label();
            this.txtFallsUnder = new System.Windows.Forms.TextBox();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TbCtrlAccountCategory.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpFalls.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccCategory)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAccountCategory
            // 
            this.TbCtrlAccountCategory.Controls.Add(this.Add);
            this.TbCtrlAccountCategory.Controls.Add(this.Edit);
            this.TbCtrlAccountCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlAccountCategory.Location = new System.Drawing.Point(-4, -3);
            this.TbCtrlAccountCategory.Margin = new System.Windows.Forms.Padding(4);
            this.TbCtrlAccountCategory.Name = "TbCtrlAccountCategory";
            this.TbCtrlAccountCategory.SelectedIndex = 0;
            this.TbCtrlAccountCategory.Size = new System.Drawing.Size(584, 355);
            this.TbCtrlAccountCategory.TabIndex = 1;
            this.TbCtrlAccountCategory.SelectedIndexChanged += new System.EventHandler(this.TbCtrlAccountCategory_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.GrpFalls);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.txtGroup1);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.lblFallsunderName);
            this.Add.Controls.Add(this.LblMainCategory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.txtFallsUnderName);
            this.Add.Controls.Add(this.txtMainCategoryName);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(4);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(4);
            this.Add.Size = new System.Drawing.Size(576, 327);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.Location = new System.Drawing.Point(112, 96);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(175, 21);
            this.TxtEntryNo.TabIndex = 15;
            this.TxtEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEntryNo_KeyDown);
            this.TxtEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntryNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(66, 99);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(42, 15);
            this.label3.TabIndex = 14;
            this.label3.Text = "Code :";
            // 
            // GrpFalls
            // 
            this.GrpFalls.Controls.Add(this.listCategory);
            this.GrpFalls.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpFalls.Location = new System.Drawing.Point(342, 6);
            this.GrpFalls.Name = "GrpFalls";
            this.GrpFalls.Size = new System.Drawing.Size(193, 302);
            this.GrpFalls.TabIndex = 13;
            this.GrpFalls.TabStop = false;
            this.GrpFalls.Text = "Falls Under";
            // 
            // listCategory
            // 
            this.listCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.listCategory.FormattingEnabled = true;
            this.listCategory.ItemHeight = 15;
            this.listCategory.Location = new System.Drawing.Point(7, 21);
            this.listCategory.Margin = new System.Windows.Forms.Padding(4);
            this.listCategory.Name = "listCategory";
            this.listCategory.Size = new System.Drawing.Size(173, 274);
            this.listCategory.TabIndex = 10;
            this.listCategory.DoubleClick += new System.EventHandler(this.listCategory_DoubleClick);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(289, 131);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 12;
            this.label1.Text = "*";
            this.label1.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(52, 132);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(57, 15);
            this.label2.TabIndex = 11;
            this.label2.Text = "Group 1 :";
            this.label2.Visible = false;
            // 
            // txtGroup1
            // 
            this.txtGroup1.BackColor = System.Drawing.SystemColors.Window;
            this.txtGroup1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtGroup1.Location = new System.Drawing.Point(112, 129);
            this.txtGroup1.Margin = new System.Windows.Forms.Padding(4);
            this.txtGroup1.MaxLength = 100;
            this.txtGroup1.Name = "txtGroup1";
            this.txtGroup1.Size = new System.Drawing.Size(175, 21);
            this.txtGroup1.TabIndex = 10;
            this.txtGroup1.Tag = "";
            this.txtGroup1.Visible = false;
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(404, 308);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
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
            this.LblS2.Location = new System.Drawing.Point(289, 69);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // lblFallsunderName
            // 
            this.lblFallsunderName.AutoSize = true;
            this.lblFallsunderName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFallsunderName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblFallsunderName.Location = new System.Drawing.Point(33, 38);
            this.lblFallsunderName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFallsunderName.Name = "lblFallsunderName";
            this.lblFallsunderName.Size = new System.Drawing.Size(76, 15);
            this.lblFallsunderName.TabIndex = 4;
            this.lblFallsunderName.Text = "Falls Under :";
            // 
            // LblMainCategory
            // 
            this.LblMainCategory.AutoSize = true;
            this.LblMainCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainCategory.Location = new System.Drawing.Point(17, 67);
            this.LblMainCategory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMainCategory.Name = "LblMainCategory";
            this.LblMainCategory.Size = new System.Drawing.Size(92, 15);
            this.LblMainCategory.TabIndex = 6;
            this.LblMainCategory.Text = "Main Category :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(184, 268);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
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
            this.BtnSubmit.Location = new System.Drawing.Point(84, 268);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // txtFallsUnderName
            // 
            this.txtFallsUnderName.BackColor = System.Drawing.SystemColors.Window;
            this.txtFallsUnderName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFallsUnderName.Location = new System.Drawing.Point(112, 38);
            this.txtFallsUnderName.Margin = new System.Windows.Forms.Padding(4);
            this.txtFallsUnderName.MaxLength = 75;
            this.txtFallsUnderName.Name = "txtFallsUnderName";
            this.txtFallsUnderName.Size = new System.Drawing.Size(175, 21);
            this.txtFallsUnderName.TabIndex = 0;
            this.txtFallsUnderName.Tag = "S Falls Under";
            // 
            // txtMainCategoryName
            // 
            this.txtMainCategoryName.BackColor = System.Drawing.SystemColors.Window;
            this.txtMainCategoryName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMainCategoryName.Location = new System.Drawing.Point(112, 67);
            this.txtMainCategoryName.Margin = new System.Windows.Forms.Padding(4);
            this.txtMainCategoryName.MaxLength = 100;
            this.txtMainCategoryName.Name = "txtMainCategoryName";
            this.txtMainCategoryName.Size = new System.Drawing.Size(175, 21);
            this.txtMainCategoryName.TabIndex = 1;
            this.txtMainCategoryName.Tag = "S Main Category Name";
            this.txtMainCategoryName.TextChanged += new System.EventHandler(this.txtMainCategoryName_TextChanged);
            this.txtMainCategoryName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMainCategoryName_KeyDown);
            this.txtMainCategoryName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMainCategoryName_KeyPress);
            this.txtMainCategoryName.Leave += new System.EventHandler(this.txtMainCategoryName_Leave);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(289, 40);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Edit.Controls.Add(this.GrdAccCategory);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.lblFallsUnder);
            this.Edit.Controls.Add(this.txtFallsUnder);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(4);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(4);
            this.Edit.Size = new System.Drawing.Size(576, 327);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdAccCategory
            // 
            this.GrdAccCategory.BackgroundColor = System.Drawing.Color.White;
            this.GrdAccCategory.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAccCategory.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdAccCategory.ColumnHeadersHeight = 40;
            this.GrdAccCategory.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAccCategory.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.Code,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdAccCategory.GridColor = System.Drawing.Color.Black;
            this.GrdAccCategory.Location = new System.Drawing.Point(31, 47);
            this.GrdAccCategory.Margin = new System.Windows.Forms.Padding(4);
            this.GrdAccCategory.Name = "GrdAccCategory";
            this.GrdAccCategory.RowHeadersWidth = 70;
            this.GrdAccCategory.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdAccCategory.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdAccCategory.Size = new System.Drawing.Size(514, 274);
            this.GrdAccCategory.TabIndex = 1;
            this.GrdAccCategory.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAccCategory_CellContentClick);
            this.GrdAccCategory.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdAccCategory_RowsAdded);
            this.GrdAccCategory.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdAccCategory_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "Falls Under";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 160;
            // 
            // DepartmentName
            // 
            this.DepartmentName.HeaderText = "Main Category";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 160;
            // 
            // Code
            // 
            this.Code.HeaderText = "Code";
            this.Code.Name = "Code";
            this.Code.Visible = false;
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
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(444, 9);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // lblFallsUnder
            // 
            this.lblFallsUnder.AutoSize = true;
            this.lblFallsUnder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFallsUnder.Location = new System.Drawing.Point(22, 16);
            this.lblFallsUnder.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFallsUnder.Name = "lblFallsUnder";
            this.lblFallsUnder.Size = new System.Drawing.Size(76, 15);
            this.lblFallsUnder.TabIndex = 3;
            this.lblFallsUnder.Text = "Falls Under :";
            // 
            // txtFallsUnder
            // 
            this.txtFallsUnder.BackColor = System.Drawing.SystemColors.Window;
            this.txtFallsUnder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFallsUnder.Location = new System.Drawing.Point(99, 16);
            this.txtFallsUnder.Margin = new System.Windows.Forms.Padding(4);
            this.txtFallsUnder.MaxLength = 50;
            this.txtFallsUnder.Name = "txtFallsUnder";
            this.txtFallsUnder.Size = new System.Drawing.Size(175, 21);
            this.txtFallsUnder.TabIndex = 0;
            this.txtFallsUnder.Tag = "";
            this.txtFallsUnder.TextChanged += new System.EventHandler(this.txtFallsUnder_TextChanged);
            this.txtFallsUnder.DoubleClick += new System.EventHandler(this.txtFallsUnder_DoubleClick);
            this.txtFallsUnder.Enter += new System.EventHandler(this.txtFallsUnder_Enter);
            this.txtFallsUnder.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtFallsUnder_KeyDown);
            this.txtFallsUnder.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtFallsUnder_KeyPress);
            this.txtFallsUnder.Leave += new System.EventHandler(this.txtFallsUnder_Leave);
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(278, 19);
            this.LblEditF1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 4;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // AccountCategory
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(579, 355);
            this.Controls.Add(this.TbCtrlAccountCategory);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "AccountCategory";
            this.Text = "Account Category";
            this.Activated += new System.EventHandler(this.AccountCategory_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.AccountCategory_FormClosing);
            this.Load += new System.EventHandler(this.AccountCategory_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.AccountCategory_KeyPress);
            this.TbCtrlAccountCategory.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.GrpFalls.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccCategory)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAccountCategory;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label lblFallsunderName;
        private System.Windows.Forms.Label LblMainCategory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox txtFallsUnderName;
        private System.Windows.Forms.TextBox txtMainCategoryName;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TabPage Edit;
        private DataGridViewEx GrdAccCategory;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label lblFallsUnder;
        private System.Windows.Forms.TextBox txtFallsUnder;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtGroup1;
        private System.Windows.Forms.GroupBox GrpFalls;
        private System.Windows.Forms.ListBox listCategory;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Code;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}