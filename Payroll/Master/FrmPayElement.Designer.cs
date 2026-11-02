namespace SWOT_MFG
{
    partial class FrmPayElement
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPayElement));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblS4 = new System.Windows.Forms.Label();
            this.cmbED = new System.Windows.Forms.ComboBox();
            this.lblCategory = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblElementCode = new System.Windows.Forms.Label();
            this.LblDescription = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtElementCode = new System.Windows.Forms.TextBox();
            this.TxtDescription = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.lblED = new System.Windows.Forms.Label();
            this.CmbCategory = new System.Windows.Forms.ComboBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.TxtShortName = new System.Windows.Forms.TextBox();
            this.lblShortName = new System.Windows.Forms.Label();
            this.TxtSElementCode = new System.Windows.Forms.TextBox();
            this.CmbSCategory = new System.Windows.Forms.ComboBox();
            this.GrdPayElement = new SWOT_MFG.DataGridViewEx();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSElementCode = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.lblSCategory = new System.Windows.Forms.Label();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbAffIN = new System.Windows.Forms.ComboBox();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DesignationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayElement)).BeginInit();
            this.GrpEdit.SuspendLayout();
            this.GrpAdd.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(584, 23);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(12, 15);
            this.LblS4.TabIndex = 19;
            this.LblS4.Text = "*";
            // 
            // cmbED
            // 
            this.cmbED.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbED.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbED.FormattingEnabled = true;
            this.cmbED.Items.AddRange(new object[] {
            "Earning",
            "Deduction"});
            this.cmbED.Location = new System.Drawing.Point(471, 20);
            this.cmbED.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.cmbED.Name = "cmbED";
            this.cmbED.Size = new System.Drawing.Size(110, 23);
            this.cmbED.TabIndex = 1;
            this.cmbED.Tag = "S (E)arning / (D)eduction ";
            // 
            // lblCategory
            // 
            this.lblCategory.AutoSize = true;
            this.lblCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblCategory.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblCategory.Location = new System.Drawing.Point(48, 22);
            this.lblCategory.Name = "lblCategory";
            this.lblCategory.Size = new System.Drawing.Size(61, 15);
            this.lblCategory.TabIndex = 9;
            this.lblCategory.Text = "Category :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(543, 115);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(649, 54);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(13, 15);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // LblElementCode
            // 
            this.LblElementCode.AutoSize = true;
            this.LblElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblElementCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblElementCode.Location = new System.Drawing.Point(18, 55);
            this.LblElementCode.Name = "LblElementCode";
            this.LblElementCode.Size = new System.Drawing.Size(91, 15);
            this.LblElementCode.TabIndex = 4;
            this.LblElementCode.Text = "Element Code :";
            // 
            // LblDescription
            // 
            this.LblDescription.AutoSize = true;
            this.LblDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDescription.Location = new System.Drawing.Point(394, 54);
            this.LblDescription.Name = "LblDescription";
            this.LblDescription.Size = new System.Drawing.Size(75, 15);
            this.LblDescription.TabIndex = 6;
            this.LblDescription.Text = "Description :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(342, 93);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(242, 93);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtElementCode
            // 
            this.TxtElementCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtElementCode.Location = new System.Drawing.Point(116, 52);
            this.TxtElementCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtElementCode.MaxLength = 50;
            this.TxtElementCode.Name = "TxtElementCode";
            this.TxtElementCode.Size = new System.Drawing.Size(110, 21);
            this.TxtElementCode.TabIndex = 2;
            this.TxtElementCode.Tag = "S Element Code";
            this.TxtElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtElementCode_KeyDown);
            this.TxtElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtElementCode_KeyPress);
            this.TxtElementCode.Validated += new System.EventHandler(this.TxtElementCode_Validated);
            // 
            // TxtDescription
            // 
            this.TxtDescription.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDescription.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDescription.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDescription.Location = new System.Drawing.Point(471, 53);
            this.TxtDescription.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDescription.MaxLength = 100;
            this.TxtDescription.Name = "TxtDescription";
            this.TxtDescription.Size = new System.Drawing.Size(175, 21);
            this.TxtDescription.TabIndex = 3;
            this.TxtDescription.Tag = "S Description";
            this.TxtDescription.Validated += new System.EventHandler(this.TxtDesignationName_Validated);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(229, 54);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // lblED
            // 
            this.lblED.AutoSize = true;
            this.lblED.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblED.Location = new System.Drawing.Point(331, 22);
            this.lblED.Name = "lblED";
            this.lblED.Size = new System.Drawing.Size(137, 15);
            this.lblED.TabIndex = 13;
            this.lblED.Text = "(E)arning / (D)eduction :";
            // 
            // CmbCategory
            // 
            this.CmbCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbCategory.FormattingEnabled = true;
            this.CmbCategory.Items.AddRange(new object[] {
            "OTHERS",
            "SALARY",
            "BASIC",
            "DA",
            "HRA",
            "CON",
            "OT",
            "AB",
            "GROSS",
            "EARNED",
            "TEAAL",
            "PF",
            "ESI",
            "SAL.ADV",
            "NIGHTSHIFT",
            "LATE",
            "BONUS",
            "ATTBONUS",
            "SUNDAY"});
            this.CmbCategory.Location = new System.Drawing.Point(116, 20);
            this.CmbCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbCategory.Name = "CmbCategory";
            this.CmbCategory.Size = new System.Drawing.Size(110, 23);
            this.CmbCategory.TabIndex = 0;
            this.CmbCategory.Tag = "S Category";
            this.CmbCategory.Validated += new System.EventHandler(this.CmbCategory_Validated);
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(229, 23);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 20;
            this.LblS3.Text = "*";
            // 
            // TxtShortName
            // 
            this.TxtShortName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtShortName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtShortName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtShortName.Location = new System.Drawing.Point(446, 190);
            this.TxtShortName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtShortName.MaxLength = 100;
            this.TxtShortName.Name = "TxtShortName";
            this.TxtShortName.Size = new System.Drawing.Size(10, 26);
            this.TxtShortName.TabIndex = 4;
            this.TxtShortName.Tag = "";
            this.TxtShortName.Visible = false;
            // 
            // lblShortName
            // 
            this.lblShortName.AutoSize = true;
            this.lblShortName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblShortName.Location = new System.Drawing.Point(473, 57);
            this.lblShortName.Name = "lblShortName";
            this.lblShortName.Size = new System.Drawing.Size(88, 18);
            this.lblShortName.TabIndex = 14;
            this.lblShortName.Text = "Short Name :";
            // 
            // TxtSElementCode
            // 
            this.TxtSElementCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSElementCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSElementCode.Location = new System.Drawing.Point(324, 22);
            this.TxtSElementCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSElementCode.MaxLength = 50;
            this.TxtSElementCode.Name = "TxtSElementCode";
            this.TxtSElementCode.Size = new System.Drawing.Size(114, 21);
            this.TxtSElementCode.TabIndex = 1;
            this.TxtSElementCode.Tag = "";
            this.TxtSElementCode.TextChanged += new System.EventHandler(this.TxtSElementCode_TextChanged);
            this.TxtSElementCode.DoubleClick += new System.EventHandler(this.TxtSElementCode_DoubleClick);
            this.TxtSElementCode.Enter += new System.EventHandler(this.TxtSElementCode_Enter);
            this.TxtSElementCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSElementCode_KeyDown);
            this.TxtSElementCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSElementCode_KeyPress);
            this.TxtSElementCode.Leave += new System.EventHandler(this.TxtSElementCode_Leave);
            // 
            // CmbSCategory
            // 
            this.CmbSCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSCategory.FormattingEnabled = true;
            this.CmbSCategory.Location = new System.Drawing.Point(116, 20);
            this.CmbSCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbSCategory.Name = "CmbSCategory";
            this.CmbSCategory.Size = new System.Drawing.Size(106, 23);
            this.CmbSCategory.TabIndex = 0;
            this.CmbSCategory.Visible = false;
            this.CmbSCategory.SelectedIndexChanged += new System.EventHandler(this.CmbSCategory_SelectedIndexChanged);
            this.CmbSCategory.Enter += new System.EventHandler(this.CmbSCategory_Enter);
            // 
            // GrdPayElement
            // 
            this.GrdPayElement.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdPayElement.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdPayElement.ColumnHeadersHeight = 40;
            this.GrdPayElement.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdPayElement.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.DesignationCode,
            this.DesignationName,
            this.Column2,
            this.Column3,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdPayElement.GridColor = System.Drawing.Color.Black;
            this.GrdPayElement.Location = new System.Drawing.Point(21, 63);
            this.GrdPayElement.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdPayElement.Name = "GrdPayElement";
            this.GrdPayElement.RowHeadersWidth = 70;
            this.GrdPayElement.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdPayElement.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdPayElement.Size = new System.Drawing.Size(688, 310);
            this.GrdPayElement.TabIndex = 4;
            this.GrdPayElement.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPayElement_CellContentClick);
            this.GrdPayElement.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdPayElement_RowsAdded);
            this.GrdPayElement.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdPayElement_RowsRemoved);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(556, 17);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSElementCode
            // 
            this.LblSElementCode.AutoSize = true;
            this.LblSElementCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSElementCode.Location = new System.Drawing.Point(230, 22);
            this.LblSElementCode.Name = "LblSElementCode";
            this.LblSElementCode.Size = new System.Drawing.Size(91, 15);
            this.LblSElementCode.TabIndex = 3;
            this.LblSElementCode.Text = "Element Code :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(443, 23);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // lblSCategory
            // 
            this.lblSCategory.AutoSize = true;
            this.lblSCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSCategory.Location = new System.Drawing.Point(52, 21);
            this.lblSCategory.Name = "lblSCategory";
            this.lblSCategory.Size = new System.Drawing.Size(61, 15);
            this.lblSCategory.TabIndex = 6;
            this.lblSCategory.Text = "Category :";
            this.lblSCategory.Visible = false;
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.TxtSElementCode);
            this.GrpEdit.Controls.Add(this.lblSCategory);
            this.GrpEdit.Controls.Add(this.CmbSCategory);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdPayElement);
            this.GrpEdit.Controls.Add(this.LblSElementCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.TxtShortName);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(7, 147);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(732, 377);
            this.GrpEdit.TabIndex = 1;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.CmbAffIN);
            this.GrpAdd.Controls.Add(this.lblCategory);
            this.GrpAdd.Controls.Add(this.LblS4);
            this.GrpAdd.Controls.Add(this.cmbED);
            this.GrpAdd.Controls.Add(this.TxtDescription);
            this.GrpAdd.Controls.Add(this.TxtElementCode);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblElementCode);
            this.GrpAdd.Controls.Add(this.lblED);
            this.GrpAdd.Controls.Add(this.LblS3);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Controls.Add(this.LblDescription);
            this.GrpAdd.Controls.Add(this.CmbCategory);
            this.GrpAdd.Controls.Add(this.lblShortName);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(7, 3);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(732, 141);
            this.GrpAdd.TabIndex = 0;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(38, 82);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 22;
            this.label1.Text = "Affected IN :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(229, 83);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 23;
            this.label2.Text = "*";
            // 
            // CmbAffIN
            // 
            this.CmbAffIN.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAffIN.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbAffIN.FormattingEnabled = true;
            this.CmbAffIN.Items.AddRange(new object[] {
            "CTC",
            "Salary",
            "Condition"});
            this.CmbAffIN.Location = new System.Drawing.Point(116, 80);
            this.CmbAffIN.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbAffIN.Name = "CmbAffIN";
            this.CmbAffIN.Size = new System.Drawing.Size(110, 23);
            this.CmbAffIN.TabIndex = 21;
            this.CmbAffIN.Tag = "S Affected IN";
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Category";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Visible = false;
            this.Column1.Width = 130;
            // 
            // DesignationCode
            // 
            this.DesignationCode.DataPropertyName = "ElementCode";
            this.DesignationCode.HeaderText = "Element Code";
            this.DesignationCode.Name = "DesignationCode";
            this.DesignationCode.ReadOnly = true;
            this.DesignationCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // DesignationName
            // 
            this.DesignationName.DataPropertyName = "Description";
            this.DesignationName.HeaderText = "Description";
            this.DesignationName.Name = "DesignationName";
            this.DesignationName.ReadOnly = true;
            this.DesignationName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DesignationName.Width = 200;
            // 
            // Column2
            // 
            this.Column2.DataPropertyName = "ED";
            this.Column2.HeaderText = "Earning / Deduction";
            this.Column2.Name = "Column2";
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 125;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "ShortName";
            this.Column3.Name = "Column3";
            this.Column3.Visible = false;
            this.Column3.Width = 120;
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
            // FrmPayElement
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(751, 532);
            this.Controls.Add(this.GrpAdd);
            this.Controls.Add(this.GrpEdit);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPayElement";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Pay Element Master";
            this.Activated += new System.EventHandler(this.FrmPayElement_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPayElement_FormClosing);
            this.Load += new System.EventHandler(this.FrmPayElement_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayElement)).EndInit();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblElementCode;
        private System.Windows.Forms.TextBox TxtElementCode;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblDescription;
        private System.Windows.Forms.TextBox TxtDescription;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSElementCode;
        private System.Windows.Forms.TextBox TxtSElementCode;
        private System.Windows.Forms.Label LblHelp;
        private DataGridViewEx GrdPayElement;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label lblCategory;
        private System.Windows.Forms.Label lblSCategory;
        private System.Windows.Forms.ComboBox CmbSCategory;
        private System.Windows.Forms.ComboBox CmbCategory;
        private System.Windows.Forms.TextBox TxtShortName;
        private System.Windows.Forms.Label lblShortName;
        private System.Windows.Forms.Label lblED;
        private System.Windows.Forms.ComboBox cmbED;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbAffIN;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DesignationName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}