namespace SWOT_MFG
{
    partial class FrmAppValueWise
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAppValueWise));
            this.TbControl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.PnlAlternate = new System.Windows.Forms.Panel();
            this.TxtInnEmpName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtinnEmpcode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtInnLevel = new System.Windows.Forms.TextBox();
            this.BtnIncancel = new System.Windows.Forms.Button();
            this.BtnInOk = new System.Windows.Forms.Button();
            this.GrdInnerData = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.AppreqD = new System.Windows.Forms.RadioButton();
            this.AppreqE = new System.Windows.Forms.RadioButton();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.AppreqN = new System.Windows.Forms.RadioButton();
            this.AppreqY = new System.Windows.Forms.RadioButton();
            this.label1 = new System.Windows.Forms.Label();
            this.LblLocation = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblHp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.CmbDOCType = new System.Windows.Forms.ComboBox();
            this.TxtNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxGrdApprSetup = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbControl.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.PnlAlternate.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInnerData)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdApprSetup)).BeginInit();
            this.SuspendLayout();
            // 
            // TbControl
            // 
            this.TbControl.Controls.Add(this.Add);
            this.TbControl.Controls.Add(this.Edit);
            this.TbControl.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbControl.Location = new System.Drawing.Point(0, 1);
            this.TbControl.Name = "TbControl";
            this.TbControl.Padding = new System.Drawing.Point(20, 3);
            this.TbControl.SelectedIndex = 0;
            this.TbControl.Size = new System.Drawing.Size(774, 427);
            this.TbControl.TabIndex = 1;
            this.TbControl.SelectedIndexChanged += new System.EventHandler(this.TbControl_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Add.Controls.Add(this.c1FlexGrid1);
            this.Add.Controls.Add(this.PnlAlternate);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblLocation);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.LblHp);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.label9);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.CmbDOCType);
            this.Add.Controls.Add(this.TxtNo);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label4);
            this.Add.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(766, 399);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.c1FlexGrid1.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.c1FlexGrid1.Location = new System.Drawing.Point(6, 68);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.ShowCursor = true;
            this.c1FlexGrid1.Size = new System.Drawing.Size(754, 265);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 6716;
            this.c1FlexGrid1.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.c1FlexGrid1_AfterEdit);
            this.c1FlexGrid1.Click += new System.EventHandler(this.c1FlexGrid1_Click);
            this.c1FlexGrid1.DoubleClick += new System.EventHandler(this.c1FlexGrid1_DoubleClick);
            this.c1FlexGrid1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGrid1_KeyDown);
            this.c1FlexGrid1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.c1FlexGrid1_KeyPress);
            // 
            // PnlAlternate
            // 
            this.PnlAlternate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.PnlAlternate.Controls.Add(this.TxtInnEmpName);
            this.PnlAlternate.Controls.Add(this.label6);
            this.PnlAlternate.Controls.Add(this.TxtinnEmpcode);
            this.PnlAlternate.Controls.Add(this.label5);
            this.PnlAlternate.Controls.Add(this.TxtInnLevel);
            this.PnlAlternate.Controls.Add(this.BtnIncancel);
            this.PnlAlternate.Controls.Add(this.BtnInOk);
            this.PnlAlternate.Controls.Add(this.GrdInnerData);
            this.PnlAlternate.Location = new System.Drawing.Point(155, 83);
            this.PnlAlternate.Name = "PnlAlternate";
            this.PnlAlternate.Size = new System.Drawing.Size(517, 259);
            this.PnlAlternate.TabIndex = 6721;
            this.PnlAlternate.Visible = false;
            // 
            // TxtInnEmpName
            // 
            this.TxtInnEmpName.BackColor = System.Drawing.Color.White;
            this.TxtInnEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInnEmpName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtInnEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInnEmpName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtInnEmpName.Location = new System.Drawing.Point(218, 40);
            this.TxtInnEmpName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtInnEmpName.MaxLength = 100;
            this.TxtInnEmpName.Name = "TxtInnEmpName";
            this.TxtInnEmpName.ReadOnly = true;
            this.TxtInnEmpName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInnEmpName.Size = new System.Drawing.Size(210, 21);
            this.TxtInnEmpName.TabIndex = 6726;
            this.TxtInnEmpName.TabStop = false;
            this.TxtInnEmpName.Tag = "";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(9, 43);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(135, 15);
            this.label6.TabIndex = 6725;
            this.label6.Text = "Primary EmloyeeCode :";
            // 
            // TxtinnEmpcode
            // 
            this.TxtinnEmpcode.BackColor = System.Drawing.Color.White;
            this.TxtinnEmpcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtinnEmpcode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtinnEmpcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtinnEmpcode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtinnEmpcode.Location = new System.Drawing.Point(145, 40);
            this.TxtinnEmpcode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtinnEmpcode.MaxLength = 100;
            this.TxtinnEmpcode.Name = "TxtinnEmpcode";
            this.TxtinnEmpcode.ReadOnly = true;
            this.TxtinnEmpcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtinnEmpcode.Size = new System.Drawing.Size(74, 21);
            this.TxtinnEmpcode.TabIndex = 6724;
            this.TxtinnEmpcode.TabStop = false;
            this.TxtinnEmpcode.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Black;
            this.label5.Location = new System.Drawing.Point(81, 18);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(61, 15);
            this.label5.TabIndex = 6723;
            this.label5.Text = "Level No :";
            // 
            // TxtInnLevel
            // 
            this.TxtInnLevel.BackColor = System.Drawing.Color.White;
            this.TxtInnLevel.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInnLevel.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtInnLevel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInnLevel.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtInnLevel.Location = new System.Drawing.Point(145, 15);
            this.TxtInnLevel.Margin = new System.Windows.Forms.Padding(4);
            this.TxtInnLevel.MaxLength = 100;
            this.TxtInnLevel.Name = "TxtInnLevel";
            this.TxtInnLevel.ReadOnly = true;
            this.TxtInnLevel.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInnLevel.Size = new System.Drawing.Size(74, 21);
            this.TxtInnLevel.TabIndex = 6722;
            this.TxtInnLevel.TabStop = false;
            this.TxtInnLevel.Tag = "";
            // 
            // BtnIncancel
            // 
            this.BtnIncancel.BackColor = System.Drawing.Color.White;
            this.BtnIncancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnIncancel.BackgroundImage")));
            this.BtnIncancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnIncancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnIncancel.ForeColor = System.Drawing.Color.White;
            this.BtnIncancel.Location = new System.Drawing.Point(260, 220);
            this.BtnIncancel.Name = "BtnIncancel";
            this.BtnIncancel.Size = new System.Drawing.Size(86, 30);
            this.BtnIncancel.TabIndex = 6721;
            this.BtnIncancel.Text = "&Cancel";
            this.BtnIncancel.UseVisualStyleBackColor = false;
            this.BtnIncancel.Click += new System.EventHandler(this.BtnIncancel_Click);
            // 
            // BtnInOk
            // 
            this.BtnInOk.BackColor = System.Drawing.Color.White;
            this.BtnInOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnInOk.BackgroundImage")));
            this.BtnInOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnInOk.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnInOk.ForeColor = System.Drawing.Color.White;
            this.BtnInOk.Location = new System.Drawing.Point(170, 220);
            this.BtnInOk.Name = "BtnInOk";
            this.BtnInOk.Size = new System.Drawing.Size(86, 30);
            this.BtnInOk.TabIndex = 6720;
            this.BtnInOk.Text = "&Ok";
            this.BtnInOk.UseVisualStyleBackColor = false;
            this.BtnInOk.Click += new System.EventHandler(this.BtnInOk_Click);
            // 
            // GrdInnerData
            // 
            this.GrdInnerData.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdInnerData.ColumnInfo = resources.GetString("GrdInnerData.ColumnInfo");
            this.GrdInnerData.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInnerData.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdInnerData.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdInnerData.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdInnerData.Location = new System.Drawing.Point(12, 67);
            this.GrdInnerData.Name = "GrdInnerData";
            this.GrdInnerData.Rows.Count = 2;
            this.GrdInnerData.Rows.DefaultSize = 20;
            this.GrdInnerData.ShowCursor = true;
            this.GrdInnerData.Size = new System.Drawing.Size(492, 148);
            this.GrdInnerData.StyleInfo = resources.GetString("GrdInnerData.StyleInfo");
            this.GrdInnerData.TabIndex = 6717;
            this.GrdInnerData.DoubleClick += new System.EventHandler(this.GrdInnerData_DoubleClick);
            this.GrdInnerData.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdInnerData_KeyDown);
            this.GrdInnerData.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdInnerData_KeyPress);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(275, 361);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(86, 30);
            this.BtnSubmit.TabIndex = 6719;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click_1);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(367, 361);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(87, 30);
            this.BtnCancel.TabIndex = 6720;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(110, 162);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(76, 15);
            this.label2.TabIndex = 6696;
            this.label2.Text = "No Of Level :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.AppreqD);
            this.groupBox2.Controls.Add(this.AppreqE);
            this.groupBox2.Location = new System.Drawing.Point(193, 106);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(201, 49);
            this.groupBox2.TabIndex = 6695;
            this.groupBox2.TabStop = false;
            // 
            // AppreqD
            // 
            this.AppreqD.AutoSize = true;
            this.AppreqD.Location = new System.Drawing.Point(106, 18);
            this.AppreqD.Name = "AppreqD";
            this.AppreqD.Size = new System.Drawing.Size(93, 19);
            this.AppreqD.TabIndex = 1;
            this.AppreqD.TabStop = true;
            this.AppreqD.Text = "Department";
            this.AppreqD.UseVisualStyleBackColor = true;
            this.AppreqD.Visible = false;
            // 
            // AppreqE
            // 
            this.AppreqE.AutoSize = true;
            this.AppreqE.Location = new System.Drawing.Point(21, 19);
            this.AppreqE.Name = "AppreqE";
            this.AppreqE.Size = new System.Drawing.Size(79, 19);
            this.AppreqE.TabIndex = 0;
            this.AppreqE.TabStop = true;
            this.AppreqE.Text = "Employee";
            this.AppreqE.UseVisualStyleBackColor = true;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.AppreqN);
            this.groupBox1.Controls.Add(this.AppreqY);
            this.groupBox1.Location = new System.Drawing.Point(193, 64);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(145, 45);
            this.groupBox1.TabIndex = 6694;
            this.groupBox1.TabStop = false;
            // 
            // AppreqN
            // 
            this.AppreqN.AutoSize = true;
            this.AppreqN.Location = new System.Drawing.Point(72, 19);
            this.AppreqN.Name = "AppreqN";
            this.AppreqN.Size = new System.Drawing.Size(43, 19);
            this.AppreqN.TabIndex = 1;
            this.AppreqN.TabStop = true;
            this.AppreqN.Text = "NO";
            this.AppreqN.UseVisualStyleBackColor = true;
            // 
            // AppreqY
            // 
            this.AppreqY.AutoSize = true;
            this.AppreqY.Location = new System.Drawing.Point(21, 19);
            this.AppreqY.Name = "AppreqY";
            this.AppreqY.Size = new System.Drawing.Size(44, 19);
            this.AppreqY.TabIndex = 0;
            this.AppreqY.TabStop = true;
            this.AppreqY.Text = "YES";
            this.AppreqY.UseVisualStyleBackColor = true;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(87, 39);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(99, 15);
            this.label1.TabIndex = 6693;
            this.label1.Text = "Document Type :";
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(126, 9);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 6692;
            this.LblLocation.Text = "Location :";
            this.LblLocation.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(456, 12);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 6689;
            this.LblS1.Text = "*";
            this.LblS1.Visible = false;
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(474, 9);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(105, 15);
            this.LblHp.TabIndex = 6688;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(265, 9);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 6691;
            this.TxtLocationName.Tag = "";
            this.TxtLocationName.Visible = false;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(193, 9);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 6690;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.Visible = false;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.label9.Location = new System.Drawing.Point(645, 377);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(113, 15);
            this.label9.TabIndex = 26;
            this.label9.Text = "* Mandatory Fields";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(447, 45);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(13, 15);
            this.label7.TabIndex = 63;
            this.label7.Text = "*";
            // 
            // CmbDOCType
            // 
            this.CmbDOCType.FormattingEnabled = true;
            this.CmbDOCType.Location = new System.Drawing.Point(194, 39);
            this.CmbDOCType.Name = "CmbDOCType";
            this.CmbDOCType.Size = new System.Drawing.Size(248, 23);
            this.CmbDOCType.TabIndex = 51;
            this.CmbDOCType.Tag = "S Price Type";
            // 
            // TxtNo
            // 
            this.TxtNo.BackColor = System.Drawing.Color.White;
            this.TxtNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNo.Location = new System.Drawing.Point(193, 161);
            this.TxtNo.MaxLength = 25;
            this.TxtNo.Name = "TxtNo";
            this.TxtNo.Size = new System.Drawing.Size(46, 23);
            this.TxtNo.TabIndex = 49;
            this.TxtNo.Tag = "";
            this.TxtNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtNo_KeyPress);
            this.TxtNo.Leave += new System.EventHandler(this.TxtNo_Leave);
            this.TxtNo.Validating += new System.ComponentModel.CancelEventHandler(this.TxtNo_Validating);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(68, 83);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(118, 15);
            this.label3.TabIndex = 6717;
            this.label3.Text = "Approved Required :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(93, 125);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(93, 15);
            this.label4.TabIndex = 6718;
            this.label4.Text = "Approved Type :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Edit.Controls.Add(this.FlxGrdApprSetup);
            this.Edit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(766, 399);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxGrdApprSetup
            // 
            this.FlxGrdApprSetup.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxGrdApprSetup.ColumnInfo = resources.GetString("FlxGrdApprSetup.ColumnInfo");
            this.FlxGrdApprSetup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdApprSetup.Location = new System.Drawing.Point(101, 20);
            this.FlxGrdApprSetup.Name = "FlxGrdApprSetup";
            this.FlxGrdApprSetup.Rows.Count = 2;
            this.FlxGrdApprSetup.Rows.DefaultSize = 20;
            this.FlxGrdApprSetup.Size = new System.Drawing.Size(563, 357);
            this.FlxGrdApprSetup.StyleInfo = resources.GetString("FlxGrdApprSetup.StyleInfo");
            this.FlxGrdApprSetup.TabIndex = 441;
            this.FlxGrdApprSetup.TabStop = false;
            this.FlxGrdApprSetup.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdApprSetup_MouseClick);
            // 
            // FrmAppValueWise
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(774, 427);
            this.Controls.Add(this.TbControl);
            this.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.Name = "FrmAppValueWise";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Approval Value Wise";
            this.Load += new System.EventHandler(this.FrmApprodSetup_Load);
            this.TbControl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.PnlAlternate.ResumeLayout(false);
            this.PnlAlternate.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInnerData)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdApprSetup)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbControl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.ComboBox CmbDOCType;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label9;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblHp;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.RadioButton AppreqD;
        private System.Windows.Forms.RadioButton AppreqE;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.RadioButton AppreqN;
        private System.Windows.Forms.RadioButton AppreqY;
        private System.Windows.Forms.TextBox TxtNo;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdApprSetup;
        private System.Windows.Forms.Panel PnlAlternate;
        public System.Windows.Forms.TextBox TxtInnEmpName;
        public System.Windows.Forms.Label label6;
        public System.Windows.Forms.TextBox TxtinnEmpcode;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtInnLevel;
        private System.Windows.Forms.Button BtnIncancel;
        private System.Windows.Forms.Button BtnInOk;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdInnerData;
    }
}