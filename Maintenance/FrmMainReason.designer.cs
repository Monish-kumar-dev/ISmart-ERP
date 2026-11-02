namespace SWOT_MFG
{
    partial class FrmMainReason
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMainReason));
            this.LblSMainCode = new System.Windows.Forms.Label();
            this.TxtSReasonCode = new System.Windows.Forms.TextBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMainGroup = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtReasonName = new System.Windows.Forms.TextBox();
            this.TxtReasonCode = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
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
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainType)).BeginInit();
            this.SuspendLayout();
            // 
            // LblSMainCode
            // 
            this.LblSMainCode.AutoSize = true;
            this.LblSMainCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSMainCode.Location = new System.Drawing.Point(68, 25);
            this.LblSMainCode.Name = "LblSMainCode";
            this.LblSMainCode.Size = new System.Drawing.Size(93, 15);
            this.LblSMainCode.TabIndex = 3;
            this.LblSMainCode.Text = "Reason Name :";
            // 
            // TxtSReasonCode
            // 
            this.TxtSReasonCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSReasonCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSReasonCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSReasonCode.Location = new System.Drawing.Point(163, 22);
            this.TxtSReasonCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSReasonCode.MaxLength = 50;
            this.TxtSReasonCode.Name = "TxtSReasonCode";
            this.TxtSReasonCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSReasonCode.TabIndex = 5;
            this.TxtSReasonCode.Tag = "";
            this.TxtSReasonCode.TextChanged += new System.EventHandler(this.TxtSMainCode_TextChanged);
            this.TxtSReasonCode.DoubleClick += new System.EventHandler(this.TxtSMainCode_DoubleClick);
            this.TxtSReasonCode.Enter += new System.EventHandler(this.TxtSMainCode_Enter);
            this.TxtSReasonCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSMainCode_KeyDown);
            this.TxtSReasonCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSMainCode_KeyPress);
            this.TxtSReasonCode.Leave += new System.EventHandler(this.TxtSMainCode_Leave);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(277, 24);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(55, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.label3);
            this.GrpAdd.Controls.Add(this.label1);
            this.GrpAdd.Controls.Add(this.LblMainGroup);
            this.GrpAdd.Controls.Add(this.label2);
            this.GrpAdd.Controls.Add(this.TxtReasonName);
            this.GrpAdd.Controls.Add(this.TxtReasonCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(4, -3);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(732, 92);
            this.GrpAdd.TabIndex = 9;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(102, 22);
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
            this.label1.Location = new System.Drawing.Point(429, 21);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(93, 15);
            this.label1.TabIndex = 25;
            this.label1.Text = "Reason Name :";
            // 
            // LblMainGroup
            // 
            this.LblMainGroup.AutoSize = true;
            this.LblMainGroup.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblMainGroup.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMainGroup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMainGroup.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMainGroup.Location = new System.Drawing.Point(14, 20);
            this.LblMainGroup.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMainGroup.Name = "LblMainGroup";
            this.LblMainGroup.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMainGroup.Size = new System.Drawing.Size(88, 15);
            this.LblMainGroup.TabIndex = 24;
            this.LblMainGroup.Text = "Reason Code :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(523, 21);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 23;
            this.label2.Text = "*";
            // 
            // TxtReasonName
            // 
            this.TxtReasonName.AcceptsReturn = true;
            this.TxtReasonName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtReasonName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReasonName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtReasonName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReasonName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtReasonName.Location = new System.Drawing.Point(538, 18);
            this.TxtReasonName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtReasonName.MaxLength = 100;
            this.TxtReasonName.Name = "TxtReasonName";
            this.TxtReasonName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtReasonName.Size = new System.Drawing.Size(184, 21);
            this.TxtReasonName.TabIndex = 2;
            this.TxtReasonName.Tag = "S Reason Name";
            this.TxtReasonName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtReasonName_KeyPress);
            this.TxtReasonName.Validated += new System.EventHandler(this.TxtReasonName_Validated);
            // 
            // TxtReasonCode
            // 
            this.TxtReasonCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtReasonCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReasonCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtReasonCode.Enabled = false;
            this.TxtReasonCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReasonCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtReasonCode.Location = new System.Drawing.Point(117, 19);
            this.TxtReasonCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtReasonCode.MaxLength = 100;
            this.TxtReasonCode.Name = "TxtReasonCode";
            this.TxtReasonCode.ReadOnly = true;
            this.TxtReasonCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtReasonCode.Size = new System.Drawing.Size(126, 21);
            this.TxtReasonCode.TabIndex = 1;
            this.TxtReasonCode.TabStop = false;
            this.TxtReasonCode.Tag = "";
            this.TxtReasonCode.TextChanged += new System.EventHandler(this.TxtMainCode_TextChanged);
            this.TxtReasonCode.Validated += new System.EventHandler(this.TxtMainCode_Validated);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(287, 56);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(607, 66);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(370, 56);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.CmbPageSize);
            this.GrpEdit.Controls.Add(this.label5);
            this.GrpEdit.Controls.Add(this.groupBox1);
            this.GrpEdit.Controls.Add(this.BtnGet);
            this.GrpEdit.Controls.Add(this.GrdMainType);
            this.GrpEdit.Controls.Add(this.LblSMainCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.TxtSReasonCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(5, 92);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(731, 358);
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
            this.CmbPageSize.Location = new System.Drawing.Point(608, 319);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.CmbPageSize.TabIndex = 15;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(536, 322);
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
            this.groupBox1.Location = new System.Drawing.Point(66, 301);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(288, 51);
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
            this.BtnGet.Location = new System.Drawing.Point(503, 15);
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
            this.GrdMainType.Location = new System.Drawing.Point(66, 53);
            this.GrdMainType.Name = "GrdMainType";
            this.GrdMainType.Rows.Count = 2;
            this.GrdMainType.Rows.DefaultSize = 20;
            this.GrdMainType.Size = new System.Drawing.Size(598, 246);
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
            this.BtnShowAll.Location = new System.Drawing.Point(589, 15);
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
            // FrmMainReason
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(740, 453);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMainReason";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Tag = "Maintenance Reason";
            this.Text = "Maintenance Reason";
            this.Activated += new System.EventHandler(this.FrmMainType_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMainType_FormClosing);
            this.Load += new System.EventHandler(this.FrmMainType_Load);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMainType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSMainCode;
        private System.Windows.Forms.TextBox TxtSReasonCode;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.GroupBox GrpEdit;
        public System.Windows.Forms.TextBox TxtReasonName;
        public System.Windows.Forms.TextBox TxtReasonCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        public System.Windows.Forms.Label LblMainGroup;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblMandatory;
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
    }
}