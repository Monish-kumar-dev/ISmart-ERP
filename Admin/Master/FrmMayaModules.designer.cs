namespace SWOT_MFG
{
    partial class FrmMayaModules
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        //protected override void Dispose(bool disposing)
        //{
        //    if (disposing && (components != null))
        //    {
        //        components.Dispose();
        //    }
        //    base.Dispose(disposing);
        //}

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMayaModules));
            this.tabMain = new System.Windows.Forms.TabControl();
            this.tabModule = new System.Windows.Forms.TabPage();
            this.Grpadd = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtModuleNo = new System.Windows.Forms.TextBox();
            this.lblNo = new System.Windows.Forms.Label();
            this.TxtModuleName = new System.Windows.Forms.TextBox();
            this.lblModuleName = new System.Windows.Forms.Label();
            this.BtnAdd = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.lblSNo = new System.Windows.Forms.Label();
            this.TxtSModuleNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdModules = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabUIModule = new System.Windows.Forms.TabPage();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.txtSUINo1 = new System.Windows.Forms.TextBox();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label15 = new System.Windows.Forms.Label();
            this.groupBox6 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.lblHelp1 = new System.Windows.Forms.Label();
            this.lblSUIName = new System.Windows.Forms.Label();
            this.txtSUINo = new System.Windows.Forms.TextBox();
            this.BtnShowAll1 = new System.Windows.Forms.Button();
            this.GrdUI = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtUINo = new System.Windows.Forms.TextBox();
            this.lblUINo = new System.Windows.Forms.Label();
            this.TxtModuleName2 = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.cmbUIType = new System.Windows.Forms.ComboBox();
            this.lblUIType = new System.Windows.Forms.Label();
            this.TxtModuleName1 = new System.Windows.Forms.TextBox();
            this.lblModuleName1 = new System.Windows.Forms.Label();
            this.TxtUIName = new System.Windows.Forms.TextBox();
            this.lblUIName = new System.Windows.Forms.Label();
            this.BtnAdd1 = new System.Windows.Forms.Button();
            this.BtnCancel1 = new System.Windows.Forms.Button();
            this.tabMain.SuspendLayout();
            this.tabModule.SuspendLayout();
            this.Grpadd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdModules)).BeginInit();
            this.tabUIModule.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox6.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdUI)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabMain
            // 
            this.tabMain.Controls.Add(this.tabModule);
            this.tabMain.Controls.Add(this.tabUIModule);
            this.tabMain.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabMain.Location = new System.Drawing.Point(0, 0);
            this.tabMain.Name = "tabMain";
            this.tabMain.SelectedIndex = 0;
            this.tabMain.Size = new System.Drawing.Size(502, 551);
            this.tabMain.TabIndex = 0;
            this.tabMain.SelectedIndexChanged += new System.EventHandler(this.tabMain_SelectedIndexChanged);
            // 
            // tabModule
            // 
            this.tabModule.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabModule.Controls.Add(this.Grpadd);
            this.tabModule.Controls.Add(this.GrpEdit);
            this.tabModule.Location = new System.Drawing.Point(4, 22);
            this.tabModule.Name = "tabModule";
            this.tabModule.Padding = new System.Windows.Forms.Padding(3);
            this.tabModule.Size = new System.Drawing.Size(494, 525);
            this.tabModule.TabIndex = 0;
            this.tabModule.Text = "Module";
            // 
            // Grpadd
            // 
            this.Grpadd.Controls.Add(this.label1);
            this.Grpadd.Controls.Add(this.TxtModuleNo);
            this.Grpadd.Controls.Add(this.lblNo);
            this.Grpadd.Controls.Add(this.TxtModuleName);
            this.Grpadd.Controls.Add(this.lblModuleName);
            this.Grpadd.Controls.Add(this.BtnAdd);
            this.Grpadd.Controls.Add(this.BtnCancel);
            this.Grpadd.Location = new System.Drawing.Point(6, -1);
            this.Grpadd.Name = "Grpadd";
            this.Grpadd.Size = new System.Drawing.Size(485, 131);
            this.Grpadd.TabIndex = 7;
            this.Grpadd.TabStop = false;
            this.Grpadd.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label1.Location = new System.Drawing.Point(98, 52);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 407;
            this.label1.Text = "*";
            // 
            // TxtModuleNo
            // 
            this.TxtModuleNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtModuleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtModuleNo.Enabled = false;
            this.TxtModuleNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtModuleNo.Location = new System.Drawing.Point(110, 17);
            this.TxtModuleNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtModuleNo.MaxLength = 5;
            this.TxtModuleNo.Name = "TxtModuleNo";
            this.TxtModuleNo.ReadOnly = true;
            this.TxtModuleNo.Size = new System.Drawing.Size(89, 21);
            this.TxtModuleNo.TabIndex = 18;
            this.TxtModuleNo.Tag = " S Module No";
            this.TxtModuleNo.TextChanged += new System.EventHandler(this.TxtModuleNo_TextChanged);
            // 
            // lblNo
            // 
            this.lblNo.AutoSize = true;
            this.lblNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblNo.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblNo.Location = new System.Drawing.Point(29, 20);
            this.lblNo.Name = "lblNo";
            this.lblNo.Size = new System.Drawing.Size(74, 15);
            this.lblNo.TabIndex = 19;
            this.lblNo.Text = "Module No :";
            // 
            // TxtModuleName
            // 
            this.TxtModuleName.BackColor = System.Drawing.Color.White;
            this.TxtModuleName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtModuleName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtModuleName.Location = new System.Drawing.Point(110, 49);
            this.TxtModuleName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtModuleName.MaxLength = 74;
            this.TxtModuleName.Name = "TxtModuleName";
            this.TxtModuleName.Size = new System.Drawing.Size(259, 21);
            this.TxtModuleName.TabIndex = 1;
            this.TxtModuleName.Tag = "";
            this.TxtModuleName.TextChanged += new System.EventHandler(this.TxtModuleName_TextChanged);
            this.TxtModuleName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtModuleName_KeyPress);
            // 
            // lblModuleName
            // 
            this.lblModuleName.AutoSize = true;
            this.lblModuleName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblModuleName.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblModuleName.Location = new System.Drawing.Point(11, 51);
            this.lblModuleName.Name = "lblModuleName";
            this.lblModuleName.Size = new System.Drawing.Size(92, 15);
            this.lblModuleName.TabIndex = 17;
            this.lblModuleName.Text = "Module Name :";
            // 
            // BtnAdd
            // 
            this.BtnAdd.BackColor = System.Drawing.Color.White;
            this.BtnAdd.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAdd.BackgroundImage")));
            this.BtnAdd.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnAdd.ForeColor = System.Drawing.Color.White;
            this.BtnAdd.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnAdd.Location = new System.Drawing.Point(159, 81);
            this.BtnAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnAdd.Name = "BtnAdd";
            this.BtnAdd.Size = new System.Drawing.Size(100, 34);
            this.BtnAdd.TabIndex = 3;
            this.BtnAdd.Text = "&Submit";
            this.BtnAdd.UseVisualStyleBackColor = false;
            this.BtnAdd.Click += new System.EventHandler(this.BtnAdd_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnCancel.Location = new System.Drawing.Point(262, 81);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.lblSNo);
            this.GrpEdit.Controls.Add(this.TxtSModuleNo);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Controls.Add(this.GrdModules);
            this.GrpEdit.Location = new System.Drawing.Point(4, 136);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Size = new System.Drawing.Size(487, 387);
            this.GrpEdit.TabIndex = 8;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblHelp.Location = new System.Drawing.Point(211, 26);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(55, 15);
            this.LblHelp.TabIndex = 31;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // lblSNo
            // 
            this.lblSNo.AutoSize = true;
            this.lblSNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblSNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblSNo.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblSNo.Location = new System.Drawing.Point(29, 25);
            this.lblSNo.Name = "lblSNo";
            this.lblSNo.Size = new System.Drawing.Size(74, 15);
            this.lblSNo.TabIndex = 30;
            this.lblSNo.Text = "Module No :";
            // 
            // TxtSModuleNo
            // 
            this.TxtSModuleNo.BackColor = System.Drawing.Color.White;
            this.TxtSModuleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSModuleNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSModuleNo.Location = new System.Drawing.Point(105, 23);
            this.TxtSModuleNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSModuleNo.MaxLength = 4;
            this.TxtSModuleNo.Name = "TxtSModuleNo";
            this.TxtSModuleNo.ReadOnly = true;
            this.TxtSModuleNo.Size = new System.Drawing.Size(91, 21);
            this.TxtSModuleNo.TabIndex = 28;
            this.TxtSModuleNo.TextChanged += new System.EventHandler(this.TxtSModuleNo_TextChanged);
            this.TxtSModuleNo.DoubleClick += new System.EventHandler(this.TxtSModuleNo_DoubleClick);
            this.TxtSModuleNo.Enter += new System.EventHandler(this.TxtSModuleNo_Enter);
            this.TxtSModuleNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSModuleNo_KeyDown);
            this.TxtSModuleNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSModuleNo_KeyPress);
            this.TxtSModuleNo.Leave += new System.EventHandler(this.TxtSModuleNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnShowAll.Location = new System.Drawing.Point(373, 15);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 29;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdModules
            // 
            this.GrdModules.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdModules.AllowFiltering = true;
            this.GrdModules.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdModules.AutoResize = true;
            this.GrdModules.ColumnInfo = resources.GetString("GrdModules.ColumnInfo");
            this.GrdModules.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdModules.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdModules.Location = new System.Drawing.Point(10, 54);
            this.GrdModules.MinimumSize = new System.Drawing.Size(465, 50);
            this.GrdModules.Name = "GrdModules";
            this.GrdModules.Rows.Count = 2;
            this.GrdModules.Rows.DefaultSize = 19;
            this.GrdModules.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdModules.Size = new System.Drawing.Size(465, 327);
            this.GrdModules.TabIndex = 7;
            this.GrdModules.TabStop = false;
            this.GrdModules.Click += new System.EventHandler(this.GrdModules_Click);
            // 
            // tabUIModule
            // 
            this.tabUIModule.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabUIModule.Controls.Add(this.groupBox2);
            this.tabUIModule.Controls.Add(this.groupBox1);
            this.tabUIModule.Location = new System.Drawing.Point(4, 22);
            this.tabUIModule.Name = "tabUIModule";
            this.tabUIModule.Padding = new System.Windows.Forms.Padding(3);
            this.tabUIModule.Size = new System.Drawing.Size(494, 526);
            this.tabUIModule.TabIndex = 1;
            this.tabUIModule.Text = "UI Module";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.txtSUINo1);
            this.groupBox2.Controls.Add(this.CmbPageSize);
            this.groupBox2.Controls.Add(this.label15);
            this.groupBox2.Controls.Add(this.groupBox6);
            this.groupBox2.Controls.Add(this.lblHelp1);
            this.groupBox2.Controls.Add(this.lblSUIName);
            this.groupBox2.Controls.Add(this.txtSUINo);
            this.groupBox2.Controls.Add(this.BtnShowAll1);
            this.groupBox2.Controls.Add(this.GrdUI);
            this.groupBox2.Location = new System.Drawing.Point(4, 170);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(487, 352);
            this.groupBox2.TabIndex = 9;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Edit";
            // 
            // txtSUINo1
            // 
            this.txtSUINo1.BackColor = System.Drawing.Color.LightGray;
            this.txtSUINo1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSUINo1.Enabled = false;
            this.txtSUINo1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSUINo1.Location = new System.Drawing.Point(150, 20);
            this.txtSUINo1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtSUINo1.MaxLength = 74;
            this.txtSUINo1.Name = "txtSUINo1";
            this.txtSUINo1.ReadOnly = true;
            this.txtSUINo1.Size = new System.Drawing.Size(157, 21);
            this.txtSUINo1.TabIndex = 414;
            this.txtSUINo1.Tag = "";
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(409, 318);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(64, 23);
            this.CmbPageSize.TabIndex = 404;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            this.CmbPageSize.Enter += new System.EventHandler(this.CmbPageSize_Enter);
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(335, 321);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(69, 15);
            this.label15.TabIndex = 405;
            this.label15.Text = "Page Size :";
            // 
            // groupBox6
            // 
            this.groupBox6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox6.Controls.Add(this.Page);
            this.groupBox6.Controls.Add(this.BtnPrevious);
            this.groupBox6.Controls.Add(this.BtnFirst);
            this.groupBox6.Controls.Add(this.BtnNext);
            this.groupBox6.Controls.Add(this.BtnLast);
            this.groupBox6.Controls.Add(this.BtnGo);
            this.groupBox6.Controls.Add(this.TxtPageNo);
            this.groupBox6.Controls.Add(this.lblPageDesc);
            this.groupBox6.Location = new System.Drawing.Point(10, 307);
            this.groupBox6.Name = "groupBox6";
            this.groupBox6.Size = new System.Drawing.Size(322, 42);
            this.groupBox6.TabIndex = 32;
            this.groupBox6.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Page.Location = new System.Drawing.Point(167, 15);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "|";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 14);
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
            this.BtnFirst.Location = new System.Drawing.Point(33, 14);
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
            this.BtnNext.Location = new System.Drawing.Point(61, 14);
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
            this.BtnLast.Location = new System.Drawing.Point(90, 14);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(268, 12);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(35, 23);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(119, 14);
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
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
            this.lblPageDesc.Size = new System.Drawing.Size(0, 13);
            this.lblPageDesc.TabIndex = 14;
            // 
            // lblHelp1
            // 
            this.lblHelp1.AutoSize = true;
            this.lblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblHelp1.Location = new System.Drawing.Point(313, 22);
            this.lblHelp1.Name = "lblHelp1";
            this.lblHelp1.Size = new System.Drawing.Size(55, 15);
            this.lblHelp1.TabIndex = 31;
            this.lblHelp1.Text = "Press F1";
            this.lblHelp1.Visible = false;
            // 
            // lblSUIName
            // 
            this.lblSUIName.AutoSize = true;
            this.lblSUIName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblSUIName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblSUIName.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblSUIName.Location = new System.Drawing.Point(27, 22);
            this.lblSUIName.Name = "lblSUIName";
            this.lblSUIName.Size = new System.Drawing.Size(62, 15);
            this.lblSUIName.TabIndex = 30;
            this.lblSUIName.Text = "UI Name :";
            // 
            // txtSUINo
            // 
            this.txtSUINo.BackColor = System.Drawing.Color.White;
            this.txtSUINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSUINo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.txtSUINo.Location = new System.Drawing.Point(93, 20);
            this.txtSUINo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtSUINo.MaxLength = 4;
            this.txtSUINo.Name = "txtSUINo";
            this.txtSUINo.ReadOnly = true;
            this.txtSUINo.Size = new System.Drawing.Size(59, 21);
            this.txtSUINo.TabIndex = 28;
            this.txtSUINo.TextChanged += new System.EventHandler(this.txtSUINo_TextChanged);
            this.txtSUINo.DoubleClick += new System.EventHandler(this.txtSUINo_DoubleClick);
            this.txtSUINo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSUINo_KeyDown);
            this.txtSUINo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSUINo_KeyPress);
            this.txtSUINo.KeyUp += new System.Windows.Forms.KeyEventHandler(this.txtSUINo_KeyUp);
            // 
            // BtnShowAll1
            // 
            this.BtnShowAll1.BackColor = System.Drawing.Color.White;
            this.BtnShowAll1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll1.BackgroundImage")));
            this.BtnShowAll1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll1.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnShowAll1.Location = new System.Drawing.Point(373, 12);
            this.BtnShowAll1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll1.Name = "BtnShowAll1";
            this.BtnShowAll1.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll1.TabIndex = 29;
            this.BtnShowAll1.Text = "Show &All";
            this.BtnShowAll1.UseVisualStyleBackColor = false;
            this.BtnShowAll1.Click += new System.EventHandler(this.BtnShowAll1_Click);
            // 
            // GrdUI
            // 
            this.GrdUI.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdUI.AllowFiltering = true;
            this.GrdUI.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdUI.AutoResize = true;
            this.GrdUI.ColumnInfo = resources.GetString("GrdUI.ColumnInfo");
            this.GrdUI.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdUI.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdUI.Location = new System.Drawing.Point(10, 52);
            this.GrdUI.MinimumSize = new System.Drawing.Size(465, 50);
            this.GrdUI.Name = "GrdUI";
            this.GrdUI.Rows.Count = 2;
            this.GrdUI.Rows.DefaultSize = 19;
            this.GrdUI.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdUI.Size = new System.Drawing.Size(465, 258);
            this.GrdUI.TabIndex = 7;
            this.GrdUI.TabStop = false;
            this.GrdUI.Click += new System.EventHandler(this.GrdUI_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtUINo);
            this.groupBox1.Controls.Add(this.lblUINo);
            this.groupBox1.Controls.Add(this.TxtModuleName2);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.cmbUIType);
            this.groupBox1.Controls.Add(this.lblUIType);
            this.groupBox1.Controls.Add(this.TxtModuleName1);
            this.groupBox1.Controls.Add(this.lblModuleName1);
            this.groupBox1.Controls.Add(this.TxtUIName);
            this.groupBox1.Controls.Add(this.lblUIName);
            this.groupBox1.Controls.Add(this.BtnAdd1);
            this.groupBox1.Controls.Add(this.BtnCancel1);
            this.groupBox1.Location = new System.Drawing.Point(6, 6);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(485, 158);
            this.groupBox1.TabIndex = 8;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Add";
            // 
            // TxtUINo
            // 
            this.TxtUINo.BackColor = System.Drawing.Color.LightGray;
            this.TxtUINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUINo.Enabled = false;
            this.TxtUINo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUINo.Location = new System.Drawing.Point(93, 68);
            this.TxtUINo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtUINo.MaxLength = 5;
            this.TxtUINo.Name = "TxtUINo";
            this.TxtUINo.ReadOnly = true;
            this.TxtUINo.Size = new System.Drawing.Size(89, 21);
            this.TxtUINo.TabIndex = 412;
            this.TxtUINo.Tag = " S Module No";
            // 
            // lblUINo
            // 
            this.lblUINo.AutoSize = true;
            this.lblUINo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblUINo.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblUINo.Location = new System.Drawing.Point(41, 70);
            this.lblUINo.Name = "lblUINo";
            this.lblUINo.Size = new System.Drawing.Size(44, 15);
            this.lblUINo.TabIndex = 413;
            this.lblUINo.Text = "UI No :";
            // 
            // TxtModuleName2
            // 
            this.TxtModuleName2.BackColor = System.Drawing.Color.LightGray;
            this.TxtModuleName2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtModuleName2.Enabled = false;
            this.TxtModuleName2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtModuleName2.Location = new System.Drawing.Point(150, 14);
            this.TxtModuleName2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtModuleName2.MaxLength = 74;
            this.TxtModuleName2.Name = "TxtModuleName2";
            this.TxtModuleName2.ReadOnly = true;
            this.TxtModuleName2.Size = new System.Drawing.Size(217, 21);
            this.TxtModuleName2.TabIndex = 411;
            this.TxtModuleName2.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label4.Location = new System.Drawing.Point(81, 43);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 410;
            this.label4.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label3.Location = new System.Drawing.Point(81, 96);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 409;
            this.label3.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label2.Location = new System.Drawing.Point(81, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 408;
            this.label2.Text = "*";
            // 
            // cmbUIType
            // 
            this.cmbUIType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbUIType.FormattingEnabled = true;
            this.cmbUIType.Items.AddRange(new object[] {
            "Master",
            "Transaction",
            "Reports",
            "Dashboard",
            "Plan And Define Program",
            "Product Design And Development",
            "Process Design And Development",
            "Product And Process Validation"});
            this.cmbUIType.Location = new System.Drawing.Point(93, 40);
            this.cmbUIType.Name = "cmbUIType";
            this.cmbUIType.Size = new System.Drawing.Size(121, 23);
            this.cmbUIType.TabIndex = 21;
            this.cmbUIType.Tag = "";
            this.cmbUIType.SelectedIndexChanged += new System.EventHandler(this.cmbUIType_SelectedIndexChanged);
            this.cmbUIType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.cmbUIType_KeyPress);
            // 
            // lblUIType
            // 
            this.lblUIType.AutoSize = true;
            this.lblUIType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblUIType.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblUIType.Location = new System.Drawing.Point(32, 40);
            this.lblUIType.Name = "lblUIType";
            this.lblUIType.Size = new System.Drawing.Size(54, 15);
            this.lblUIType.TabIndex = 20;
            this.lblUIType.Text = "UI Type :";
            // 
            // TxtModuleName1
            // 
            this.TxtModuleName1.BackColor = System.Drawing.Color.White;
            this.TxtModuleName1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtModuleName1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtModuleName1.Location = new System.Drawing.Point(93, 14);
            this.TxtModuleName1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtModuleName1.MaxLength = 74;
            this.TxtModuleName1.Name = "TxtModuleName1";
            this.TxtModuleName1.Size = new System.Drawing.Size(57, 21);
            this.TxtModuleName1.TabIndex = 18;
            this.TxtModuleName1.Tag = "";
            this.TxtModuleName1.DoubleClick += new System.EventHandler(this.TxtModuleName1_DoubleClick);
            this.TxtModuleName1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtModuleName1_KeyDown);
            this.TxtModuleName1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtModuleName1_KeyPress);
            // 
            // lblModuleName1
            // 
            this.lblModuleName1.AutoSize = true;
            this.lblModuleName1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblModuleName1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblModuleName1.Location = new System.Drawing.Point(30, 15);
            this.lblModuleName1.Name = "lblModuleName1";
            this.lblModuleName1.Size = new System.Drawing.Size(55, 15);
            this.lblModuleName1.TabIndex = 19;
            this.lblModuleName1.Text = "Module :";
            // 
            // TxtUIName
            // 
            this.TxtUIName.BackColor = System.Drawing.Color.White;
            this.TxtUIName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUIName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtUIName.Location = new System.Drawing.Point(93, 94);
            this.TxtUIName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtUIName.MaxLength = 74;
            this.TxtUIName.Name = "TxtUIName";
            this.TxtUIName.Size = new System.Drawing.Size(274, 21);
            this.TxtUIName.TabIndex = 1;
            this.TxtUIName.Tag = "";
            this.TxtUIName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtUIName_KeyPress);
            // 
            // lblUIName
            // 
            this.lblUIName.AutoSize = true;
            this.lblUIName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblUIName.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblUIName.Location = new System.Drawing.Point(23, 95);
            this.lblUIName.Name = "lblUIName";
            this.lblUIName.Size = new System.Drawing.Size(62, 15);
            this.lblUIName.TabIndex = 17;
            this.lblUIName.Text = "UI Name :";
            // 
            // BtnAdd1
            // 
            this.BtnAdd1.BackColor = System.Drawing.Color.White;
            this.BtnAdd1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAdd1.BackgroundImage")));
            this.BtnAdd1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAdd1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnAdd1.ForeColor = System.Drawing.Color.White;
            this.BtnAdd1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnAdd1.Location = new System.Drawing.Point(117, 120);
            this.BtnAdd1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnAdd1.Name = "BtnAdd1";
            this.BtnAdd1.Size = new System.Drawing.Size(100, 34);
            this.BtnAdd1.TabIndex = 3;
            this.BtnAdd1.Text = "&Submit";
            this.BtnAdd1.UseVisualStyleBackColor = false;
            this.BtnAdd1.Click += new System.EventHandler(this.BtnAdd1_Click);
            // 
            // BtnCancel1
            // 
            this.BtnCancel1.BackColor = System.Drawing.Color.White;
            this.BtnCancel1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel1.BackgroundImage")));
            this.BtnCancel1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel1.ForeColor = System.Drawing.Color.White;
            this.BtnCancel1.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnCancel1.Location = new System.Drawing.Point(220, 120);
            this.BtnCancel1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel1.Name = "BtnCancel1";
            this.BtnCancel1.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel1.TabIndex = 4;
            this.BtnCancel1.Text = "&Cancel";
            this.BtnCancel1.UseVisualStyleBackColor = false;
            this.BtnCancel1.Click += new System.EventHandler(this.BtnCancel1_Click);
            // 
            // FrmMayaModules
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(502, 551);
            this.Controls.Add(this.tabMain);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MaximumSize = new System.Drawing.Size(508, 580);
            this.MinimizeBox = false;
            this.MinimumSize = new System.Drawing.Size(508, 580);
            this.Name = "FrmMayaModules";
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Module Details";
            this.Text = "Module Details";
            this.Load += new System.EventHandler(this.FrmMayaModules_Load);
            this.tabMain.ResumeLayout(false);
            this.tabModule.ResumeLayout(false);
            this.Grpadd.ResumeLayout(false);
            this.Grpadd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdModules)).EndInit();
            this.tabUIModule.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox6.ResumeLayout(false);
            this.groupBox6.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdUI)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabMain;
        private System.Windows.Forms.TabPage tabModule;
        private System.Windows.Forms.GroupBox Grpadd;
        private System.Windows.Forms.TextBox TxtModuleNo;
        private System.Windows.Forms.Label lblNo;
        private System.Windows.Forms.TextBox TxtModuleName;
        private System.Windows.Forms.Label lblModuleName;
        private System.Windows.Forms.Button BtnAdd;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox GrpEdit;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdModules;
        private System.Windows.Forms.TabPage tabUIModule;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label lblSNo;
        private System.Windows.Forms.TextBox TxtSModuleNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox cmbUIType;
        private System.Windows.Forms.Label lblUIType;
        private System.Windows.Forms.TextBox TxtModuleName1;
        private System.Windows.Forms.Label lblModuleName1;
        private System.Windows.Forms.TextBox TxtUIName;
        private System.Windows.Forms.Label lblUIName;
        private System.Windows.Forms.Button BtnAdd1;
        private System.Windows.Forms.Button BtnCancel1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label lblHelp1;
        private System.Windows.Forms.Label lblSUIName;
        private System.Windows.Forms.TextBox txtSUINo;
        private System.Windows.Forms.Button BtnShowAll1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdUI;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox groupBox6;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.TextBox TxtModuleName2;
        private System.Windows.Forms.TextBox TxtUINo;
        private System.Windows.Forms.Label lblUINo;
        private System.Windows.Forms.TextBox txtSUINo1;

    }
}

