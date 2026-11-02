namespace SWOT_MFG
{
    partial class FrmMainType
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMainType));
            this.LblSMainCode = new System.Windows.Forms.Label();
            this.TxtSMainCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMainGroup = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtMainName = new System.Windows.Forms.TextBox();
            this.TxtMainCode = new System.Windows.Forms.TextBox();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.BtnGet = new System.Windows.Forms.Button();
            this.GrdMainType = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TabMainCategory = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdflxEqualItem = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblRowDel = new System.Windows.Forms.Label();
            this.lblRowIns = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrpEdit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainType)).BeginInit();
            this.TabMainCategory.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdflxEqualItem)).BeginInit();
            this.Edit.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblSMainCode
            // 
            this.LblSMainCode.AutoSize = true;
            this.LblSMainCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSMainCode.Location = new System.Drawing.Point(68, 25);
            this.LblSMainCode.Name = "LblSMainCode";
            this.LblSMainCode.Size = new System.Drawing.Size(176, 15);
            this.LblSMainCode.TabIndex = 3;
            this.LblSMainCode.Text = "Maintenance Category  Name :";
            // 
            // TxtSMainCode
            // 
            this.TxtSMainCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSMainCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSMainCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSMainCode.Location = new System.Drawing.Point(246, 22);
            this.TxtSMainCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSMainCode.MaxLength = 50;
            this.TxtSMainCode.Name = "TxtSMainCode";
            this.TxtSMainCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSMainCode.TabIndex = 5;
            this.TxtSMainCode.Tag = "";
            this.TxtSMainCode.TextChanged += new System.EventHandler(this.TxtSMainCode_TextChanged);
            this.TxtSMainCode.DoubleClick += new System.EventHandler(this.TxtSMainCode_DoubleClick);
            this.TxtSMainCode.Enter += new System.EventHandler(this.TxtSMainCode_Enter);
            this.TxtSMainCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSMainCode_KeyDown);
            this.TxtSMainCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSMainCode_KeyPress);
            this.TxtSMainCode.Leave += new System.EventHandler(this.TxtSMainCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(360, 24);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(55, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(188, 17);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 59;
            this.label3.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(384, 16);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(176, 15);
            this.label1.TabIndex = 25;
            this.label1.Text = "Maintenance Category  Name :";
            // 
            // LblMainGroup
            // 
            this.LblMainGroup.AutoSize = true;
            this.LblMainGroup.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblMainGroup.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMainGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainGroup.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMainGroup.Location = new System.Drawing.Point(16, 16);
            this.LblMainGroup.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMainGroup.Name = "LblMainGroup";
            this.LblMainGroup.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMainGroup.Size = new System.Drawing.Size(168, 15);
            this.LblMainGroup.TabIndex = 24;
            this.LblMainGroup.Text = "Maintenance Category Code :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(563, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 23;
            this.label2.Text = "*";
            // 
            // TxtMainName
            // 
            this.TxtMainName.AcceptsReturn = true;
            this.TxtMainName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMainName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtMainName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtMainName.Location = new System.Drawing.Point(578, 14);
            this.TxtMainName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtMainName.MaxLength = 100;
            this.TxtMainName.Name = "TxtMainName";
            this.TxtMainName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtMainName.Size = new System.Drawing.Size(184, 21);
            this.TxtMainName.TabIndex = 2;
            this.TxtMainName.Tag = "S Maintenance Name";
            this.TxtMainName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainName_KeyPress);
            this.TxtMainName.Validated += new System.EventHandler(this.TxtMainName_Validated);
            // 
            // TxtMainCode
            // 
            this.TxtMainCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtMainCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtMainCode.Enabled = false;
            this.TxtMainCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtMainCode.Location = new System.Drawing.Point(202, 14);
            this.TxtMainCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtMainCode.MaxLength = 100;
            this.TxtMainCode.Name = "TxtMainCode";
            this.TxtMainCode.ReadOnly = true;
            this.TxtMainCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtMainCode.Size = new System.Drawing.Size(126, 21);
            this.TxtMainCode.TabIndex = 1;
            this.TxtMainCode.TabStop = false;
            this.TxtMainCode.Tag = "";
            this.TxtMainCode.TextChanged += new System.EventHandler(this.TxtMainCode_TextChanged);
            this.TxtMainCode.Validated += new System.EventHandler(this.TxtMainCode_Validated);
            // 
            // GrpEdit
            // 
            this.GrpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.BtnGet);
            this.GrpEdit.Controls.Add(this.GrdMainType);
            this.GrpEdit.Controls.Add(this.LblSMainCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSMainCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(5, 2);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(843, 507);
            this.GrpEdit.TabIndex = 10;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(662, 463);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.CmbPageSize.TabIndex = 15;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(590, 466);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 21;
            this.label5.Text = "Page Size :";
            // 
            // groupBox1
            // 
            this.groupBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox1.Controls.Add(this.Page);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnGo);
            this.groupBox1.Controls.Add(this.TxtPageNo);
            this.groupBox1.Controls.Add(this.lblPageDesc);
            this.groupBox1.Location = new System.Drawing.Point(120, 450);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(295, 51);
            this.groupBox1.TabIndex = 13;
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(173, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 18;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 18);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 9;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(33, 18);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 10;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 18);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 18);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(242, 17);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 23);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(123, 19);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.ReadOnly = true;
            this.TxtPageNo.Size = new System.Drawing.Size(46, 21);
            this.TxtPageNo.TabIndex = 13;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(560, 15);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 6;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // GrdMainType
            // 
            this.GrdMainType.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdMainType.ColumnInfo = resources.GetString("GrdMainType.ColumnInfo");
            this.GrdMainType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdMainType.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdMainType.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdMainType.Location = new System.Drawing.Point(67, 53);
            this.GrdMainType.Name = "GrdMainType";
            this.GrdMainType.Rows.Count = 2;
            this.GrdMainType.Rows.DefaultSize = 20;
            this.GrdMainType.Size = new System.Drawing.Size(599, 391);
            this.GrdMainType.StyleInfo = resources.GetString("GrdMainType.StyleInfo");
            this.GrdMainType.TabIndex = 8;
            this.GrdMainType.TabStop = false;
            this.GrdMainType.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdMainType_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(646, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 7;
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
            // TabMainCategory
            // 
            this.TabMainCategory.Controls.Add(this.Add);
            this.TabMainCategory.Controls.Add(this.Edit);
            this.TabMainCategory.Location = new System.Drawing.Point(4, 2);
            this.TabMainCategory.Name = "TabMainCategory";
            this.TabMainCategory.SelectedIndex = 0;
            this.TabMainCategory.Size = new System.Drawing.Size(795, 541);
            this.TabMainCategory.TabIndex = 11;
            this.TabMainCategory.TabStop = false;
            this.TabMainCategory.SelectedIndexChanged += new System.EventHandler(this.TabMainCategory_SelectedIndexChanged);
            this.TabMainCategory.TabIndexChanged += new System.EventHandler(this.TabMainCategory_TabIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblMainGroup);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.TxtMainName);
            this.Add.Controls.Add(this.TxtMainCode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(787, 513);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdflxEqualItem);
            this.groupBox2.Controls.Add(this.LblRowDel);
            this.groupBox2.Controls.Add(this.lblRowIns);
            this.groupBox2.Controls.Add(this.lblhelp1);
            this.groupBox2.Location = new System.Drawing.Point(7, 74);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(775, 383);
            this.groupBox2.TabIndex = 60;
            this.groupBox2.TabStop = false;
            // 
            // GrdflxEqualItem
            // 
            this.GrdflxEqualItem.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdflxEqualItem.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdflxEqualItem.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdflxEqualItem.ColumnInfo = resources.GetString("GrdflxEqualItem.ColumnInfo");
            this.GrdflxEqualItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdflxEqualItem.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdflxEqualItem.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdflxEqualItem.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdflxEqualItem.Location = new System.Drawing.Point(85, 33);
            this.GrdflxEqualItem.Name = "GrdflxEqualItem";
            this.GrdflxEqualItem.Rows.Count = 2;
            this.GrdflxEqualItem.Rows.DefaultSize = 20;
            this.GrdflxEqualItem.Size = new System.Drawing.Size(560, 343);
            this.GrdflxEqualItem.StyleInfo = resources.GetString("GrdflxEqualItem.StyleInfo");
            this.GrdflxEqualItem.TabIndex = 6;
            this.GrdflxEqualItem.Tag = "SOOO";
            this.GrdflxEqualItem.Enter += new System.EventHandler(this.GrdflxEqualItem_Enter);
            this.GrdflxEqualItem.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdflxEqualItem_KeyDown);
            this.GrdflxEqualItem.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdflxEqualItem_KeyPress);
            this.GrdflxEqualItem.Leave += new System.EventHandler(this.GrdflxEqualItem_Leave);
            this.GrdflxEqualItem.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.GrdflxEqualItem_MouseDoubleClick_1);
            // 
            // LblRowDel
            // 
            this.LblRowDel.AutoSize = true;
            this.LblRowDel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowDel.ForeColor = System.Drawing.Color.Blue;
            this.LblRowDel.Location = new System.Drawing.Point(421, 15);
            this.LblRowDel.Name = "LblRowDel";
            this.LblRowDel.Size = new System.Drawing.Size(139, 15);
            this.LblRowDel.TabIndex = 6651;
            this.LblRowDel.Text = "Press F2 To Delete Row";
            this.LblRowDel.Visible = false;
            // 
            // lblRowIns
            // 
            this.lblRowIns.AutoSize = true;
            this.lblRowIns.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblRowIns.ForeColor = System.Drawing.Color.Blue;
            this.lblRowIns.Location = new System.Drawing.Point(167, 15);
            this.lblRowIns.Name = "lblRowIns";
            this.lblRowIns.Size = new System.Drawing.Size(133, 15);
            this.lblRowIns.TabIndex = 91;
            this.lblRowIns.Text = "Press F3 To Insert Row";
            this.lblRowIns.Visible = false;
            this.lblRowIns.Click += new System.EventHandler(this.lblRowIns_Click);
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(28, 15);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(55, 15);
            this.lblhelp1.TabIndex = 90;
            this.lblhelp1.Text = "Press F1";
            this.lblhelp1.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(359, 478);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(653, 478);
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
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(276, 478);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrpEdit);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(787, 513);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FrmMainType
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(798, 546);
            this.Controls.Add(this.TabMainCategory);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMainType";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Tag = "Maintenance Category";
            this.Text = "Maintenance Category";
            this.Activated += new System.EventHandler(this.FrmMainType_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMainType_FormClosing);
            this.Load += new System.EventHandler(this.FrmMainType_Load);
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainType)).EndInit();
            this.TabMainCategory.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdflxEqualItem)).EndInit();
            this.Edit.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSMainCode;
        private System.Windows.Forms.TextBox TxtSMainCode;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.GroupBox GrpEdit;
        public System.Windows.Forms.TextBox TxtMainName;
        public System.Windows.Forms.TextBox TxtMainCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        public System.Windows.Forms.Label LblMainGroup;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdMainType;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TabControl TabMainCategory;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdflxEqualItem;
        private System.Windows.Forms.Label LblRowDel;
        private System.Windows.Forms.Label lblRowIns;
        private System.Windows.Forms.Label lblhelp1;
    }
}