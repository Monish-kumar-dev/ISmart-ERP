namespace SWOT_MFG
{
    partial class UserRoleMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(UserRoleMaster));
            this.TblRole = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdRole = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtRoleName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtRoleCode = new System.Windows.Forms.TextBox();
            this.LblRoleCode = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label35 = new System.Windows.Forms.Label();
            this.GrpBox6 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.GrbFilter = new System.Windows.Forms.GroupBox();
            this.LblF11 = new System.Windows.Forms.Label();
            this.TxtSRoleName = new System.Windows.Forms.TextBox();
            this.TxtSRoleCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.FlxGrdRoleMaster = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TblRole.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRole)).BeginInit();
            this.Edit.SuspendLayout();
            this.GrpBox6.SuspendLayout();
            this.GrbFilter.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRoleMaster)).BeginInit();
            this.SuspendLayout();
            // 
            // TblRole
            // 
            this.TblRole.Controls.Add(this.Add);
            this.TblRole.Controls.Add(this.Edit);
            this.TblRole.Location = new System.Drawing.Point(0, 1);
            this.TblRole.Name = "TblRole";
            this.TblRole.SelectedIndex = 0;
            this.TblRole.Size = new System.Drawing.Size(978, 594);
            this.TblRole.TabIndex = 0;
            this.TblRole.SelectedIndexChanged += new System.EventHandler(this.TblRole_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.GrdRole);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtRoleName);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.TxtRoleCode);
            this.Add.Controls.Add(this.LblRoleCode);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(970, 566);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label3.Location = new System.Drawing.Point(853, 542);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(109, 15);
            this.label3.TabIndex = 191;
            this.label3.Text = "* Mandatory Fields";
            // 
            // GrdRole
            // 
            this.GrdRole.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdRole.AllowUserResizing = C1.Win.C1FlexGrid.Classic.AllowUserResizeSettings.flexResizeNone;
            this.GrdRole.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.GrdRole.BackColorFixed = System.Drawing.Color.LightSteelBlue;
            this.GrdRole.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdRole.Cols = 8;
            this.GrdRole.ColumnInfo = resources.GetString("GrdRole.ColumnInfo");
            this.GrdRole.FixedCols = 0;
            this.GrdRole.Font = new System.Drawing.Font("Arial", 9F);
            this.GrdRole.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdRole.Location = new System.Drawing.Point(7, 54);
            this.GrdRole.Name = "GrdRole";
            this.GrdRole.NodeClosedPicture = null;
            this.GrdRole.NodeOpenPicture = null;
            this.GrdRole.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdRole.OutlineCol = -1;
            this.GrdRole.Rows = 1;
            this.GrdRole.Size = new System.Drawing.Size(960, 461);
            this.GrdRole.StyleInfo = resources.GetString("GrdRole.StyleInfo");
            this.GrdRole.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.GrdRole.TabIndex = 190;
            this.GrdRole.TextStyle = C1.Win.C1FlexGrid.Classic.TextStyleSettings.flexTextInsetLight;
            this.GrdRole.TextStyleFixed = C1.Win.C1FlexGrid.Classic.TextStyleSettings.flexTextInsetLight;
            this.GrdRole.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdRole.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdRole.CellChanged += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdRole_CellChanged);
            this.GrdRole.Click += new System.EventHandler(this.GrdRole_Click);
            this.GrdRole.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdRole_KeyDown);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(545, 20);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 188;
            this.label2.Text = "*";
            // 
            // TxtRoleName
            // 
            this.TxtRoleName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRoleName.Location = new System.Drawing.Point(561, 17);
            this.TxtRoleName.MaxLength = 49;
            this.TxtRoleName.Name = "TxtRoleName";
            this.TxtRoleName.Size = new System.Drawing.Size(232, 21);
            this.TxtRoleName.TabIndex = 2;
            this.TxtRoleName.Tag = "S Role Name";
            this.TxtRoleName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRoleName_KeyPress);
            this.TxtRoleName.Validated += new System.EventHandler(this.TxtRoleName_Validated);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(470, 17);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(76, 15);
            this.label1.TabIndex = 185;
            this.label1.Text = "Role Name :";
            // 
            // TxtRoleCode
            // 
            this.TxtRoleCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtRoleCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRoleCode.Enabled = false;
            this.TxtRoleCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRoleCode.Location = new System.Drawing.Point(220, 17);
            this.TxtRoleCode.Name = "TxtRoleCode";
            this.TxtRoleCode.Size = new System.Drawing.Size(113, 21);
            this.TxtRoleCode.TabIndex = 1;
            this.TxtRoleCode.Tag = "";
            // 
            // LblRoleCode
            // 
            this.LblRoleCode.AutoSize = true;
            this.LblRoleCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblRoleCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblRoleCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRoleCode.ForeColor = System.Drawing.Color.Black;
            this.LblRoleCode.Location = new System.Drawing.Point(142, 19);
            this.LblRoleCode.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LblRoleCode.Name = "LblRoleCode";
            this.LblRoleCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblRoleCode.Size = new System.Drawing.Size(71, 15);
            this.LblRoleCode.TabIndex = 183;
            this.LblRoleCode.Text = "Role Code :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(399, 522);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(81, 35);
            this.BtnSubmit.TabIndex = 115;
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
            this.BtnCancel.Location = new System.Drawing.Point(495, 522);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(81, 35);
            this.BtnCancel.TabIndex = 116;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.CmbPageSize);
            this.Edit.Controls.Add(this.label35);
            this.Edit.Controls.Add(this.GrpBox6);
            this.Edit.Controls.Add(this.GrbFilter);
            this.Edit.Controls.Add(this.FlxGrdRoleMaster);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(970, 566);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(751, 480);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(64, 23);
            this.CmbPageSize.TabIndex = 20;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label35
            // 
            this.label35.AutoSize = true;
            this.label35.Location = new System.Drawing.Point(676, 483);
            this.label35.Name = "label35";
            this.label35.Size = new System.Drawing.Size(69, 15);
            this.label35.TabIndex = 21;
            this.label35.Text = "Page Size :";
            // 
            // GrpBox6
            // 
            this.GrpBox6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.GrpBox6.Controls.Add(this.Page);
            this.GrpBox6.Controls.Add(this.BtnPrevious);
            this.GrpBox6.Controls.Add(this.BtnFirst);
            this.GrpBox6.Controls.Add(this.BtnNext);
            this.GrpBox6.Controls.Add(this.BtnLast);
            this.GrpBox6.Controls.Add(this.BtnGo);
            this.GrpBox6.Controls.Add(this.TxtPageNo);
            this.GrpBox6.Controls.Add(this.lblPageDesc);
            this.GrpBox6.Location = new System.Drawing.Point(72, 464);
            this.GrpBox6.Name = "GrpBox6";
            this.GrpBox6.Size = new System.Drawing.Size(449, 59);
            this.GrpBox6.TabIndex = 19;
            this.GrpBox6.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(197, 24);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(9, 21);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 11;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(41, 21);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 12;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(76, 21);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 13;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(111, 21);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 14;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(300, 20);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(40, 27);
            this.BtnGo.TabIndex = 16;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(142, 21);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(49, 21);
            this.TxtPageNo.TabIndex = 15;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(178, 7);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // GrbFilter
            // 
            this.GrbFilter.Controls.Add(this.LblF11);
            this.GrbFilter.Controls.Add(this.TxtSRoleName);
            this.GrbFilter.Controls.Add(this.TxtSRoleCode);
            this.GrbFilter.Controls.Add(this.label4);
            this.GrbFilter.Controls.Add(this.BtnProcess);
            this.GrbFilter.Controls.Add(this.BtnShowAll);
            this.GrbFilter.Location = new System.Drawing.Point(75, 47);
            this.GrbFilter.Name = "GrbFilter";
            this.GrbFilter.Size = new System.Drawing.Size(740, 53);
            this.GrbFilter.TabIndex = 4;
            this.GrbFilter.TabStop = false;
            this.GrbFilter.Text = "Filter";
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(382, 24);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6667;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // TxtSRoleName
            // 
            this.TxtSRoleName.AcceptsReturn = true;
            this.TxtSRoleName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSRoleName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSRoleName.Enabled = false;
            this.TxtSRoleName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSRoleName.Location = new System.Drawing.Point(205, 20);
            this.TxtSRoleName.Name = "TxtSRoleName";
            this.TxtSRoleName.ReadOnly = true;
            this.TxtSRoleName.Size = new System.Drawing.Size(170, 23);
            this.TxtSRoleName.TabIndex = 6666;
            this.TxtSRoleName.TabStop = false;
            // 
            // TxtSRoleCode
            // 
            this.TxtSRoleCode.AcceptsReturn = true;
            this.TxtSRoleCode.BackColor = System.Drawing.Color.White;
            this.TxtSRoleCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSRoleCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSRoleCode.Location = new System.Drawing.Point(105, 20);
            this.TxtSRoleCode.Name = "TxtSRoleCode";
            this.TxtSRoleCode.Size = new System.Drawing.Size(100, 23);
            this.TxtSRoleCode.TabIndex = 2;
            this.TxtSRoleCode.DoubleClick += new System.EventHandler(this.TxtSRoleCode_DoubleClick);
            this.TxtSRoleCode.Enter += new System.EventHandler(this.TxtSRoleCode_Enter);
            this.TxtSRoleCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRoleCode_KeyDown);
            this.TxtSRoleCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRoleCode_KeyPress);
            this.TxtSRoleCode.Leave += new System.EventHandler(this.TxtSRoleCode_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(33, 24);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(67, 15);
            this.label4.TabIndex = 6665;
            this.label4.Text = "Role Code :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(522, 17);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 8;
            this.BtnProcess.Text = "&Get";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(603, 17);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 9;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FlxGrdRoleMaster
            // 
            this.FlxGrdRoleMaster.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxGrdRoleMaster.AllowEditing = false;
            this.FlxGrdRoleMaster.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxGrdRoleMaster.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdRoleMaster.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdRoleMaster.ColumnInfo = resources.GetString("FlxGrdRoleMaster.ColumnInfo");
            this.FlxGrdRoleMaster.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdRoleMaster.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdRoleMaster.Location = new System.Drawing.Point(75, 115);
            this.FlxGrdRoleMaster.MinimumSize = new System.Drawing.Size(100, 57);
            this.FlxGrdRoleMaster.Name = "FlxGrdRoleMaster";
            this.FlxGrdRoleMaster.Rows.Count = 2;
            this.FlxGrdRoleMaster.Rows.DefaultSize = 20;
            this.FlxGrdRoleMaster.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlxGrdRoleMaster.Size = new System.Drawing.Size(740, 332);
            this.FlxGrdRoleMaster.StyleInfo = resources.GetString("FlxGrdRoleMaster.StyleInfo");
            this.FlxGrdRoleMaster.TabIndex = 3;
            this.FlxGrdRoleMaster.TabStop = false;
            this.FlxGrdRoleMaster.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdRoleMaster_MouseClick);
            // 
            // UserRoleMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(978, 594);
            this.Controls.Add(this.TblRole);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "UserRoleMaster";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Role Master";
            this.Text = "Role Master";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.UserRoleMaster_FormClosing);
            this.Load += new System.EventHandler(this.UserRoleMaster_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.UserRoleMaster_KeyPress);
            this.TblRole.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRole)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.GrpBox6.ResumeLayout(false);
            this.GrpBox6.PerformLayout();
            this.GrbFilter.ResumeLayout(false);
            this.GrbFilter.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRoleMaster)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblRole;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtRoleName;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtRoleCode;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdRole;
        public System.Windows.Forms.Label LblRoleCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdRoleMaster;
        private System.Windows.Forms.GroupBox GrbFilter;
        private System.Windows.Forms.TextBox TxtSRoleName;
        private System.Windows.Forms.TextBox TxtSRoleCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label35;
        private System.Windows.Forms.GroupBox GrpBox6;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.Label label3;
    }
}