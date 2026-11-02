namespace SWOT_MFG
{
    partial class FrmPlanVsActual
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPlanVsActual));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.LblReqBy = new System.Windows.Forms.Label();
            this.TxtReqBy = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxFRProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.DTP = new System.Windows.Forms.DateTimePicker();
            this.LblReqDate = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocationCode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSFRProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtSRequestNo = new System.Windows.Forms.TextBox();
            this.LblS = new System.Windows.Forms.Label();
            this.TxtSLocName = new System.Windows.Forms.TextBox();
            this.TxtSLocCode = new System.Windows.Forms.TextBox();
            this.lblSLocCode = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxFRProduct)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFRProduct)).BeginInit();
            this.groupBox4.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(969, 481);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox3);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(961, 455);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.LblReqBy);
            this.groupBox3.Controls.Add(this.TxtReqBy);
            this.groupBox3.Controls.Add(this.BtnCancel);
            this.groupBox3.Controls.Add(this.BtnSubmit);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox3.Location = new System.Drawing.Point(3, 383);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(955, 69);
            this.groupBox3.TabIndex = 3;
            this.groupBox3.TabStop = false;
            // 
            // LblReqBy
            // 
            this.LblReqBy.AutoSize = true;
            this.LblReqBy.Location = new System.Drawing.Point(669, 20);
            this.LblReqBy.Name = "LblReqBy";
            this.LblReqBy.Size = new System.Drawing.Size(71, 13);
            this.LblReqBy.TabIndex = 262;
            this.LblReqBy.Text = "Request By  :";
            // 
            // TxtReqBy
            // 
            this.TxtReqBy.Location = new System.Drawing.Point(741, 17);
            this.TxtReqBy.Name = "TxtReqBy";
            this.TxtReqBy.Size = new System.Drawing.Size(144, 20);
            this.TxtReqBy.TabIndex = 261;
            this.TxtReqBy.DoubleClick += new System.EventHandler(this.TxtReqBy_DoubleClick);
            this.TxtReqBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtReqBy_KeyDown);
            this.TxtReqBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtReqBy_KeyPress);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(478, 27);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 260;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(372, 27);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 259;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxFRProduct);
            this.groupBox2.Location = new System.Drawing.Point(3, 68);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(955, 326);
            this.groupBox2.TabIndex = 2;
            this.groupBox2.TabStop = false;
            // 
            // FlxFRProduct
            // 
            this.FlxFRProduct.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxFRProduct.AutoGenerateColumns = false;
            this.FlxFRProduct.BackColor = System.Drawing.SystemColors.ScrollBar;
            this.FlxFRProduct.ColumnInfo = resources.GetString("FlxFRProduct.ColumnInfo");
            this.FlxFRProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxFRProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFRProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFRProduct.Location = new System.Drawing.Point(4, 11);
            this.FlxFRProduct.Name = "FlxFRProduct";
            this.FlxFRProduct.Rows.Count = 2;
            this.FlxFRProduct.Rows.DefaultSize = 20;
            this.FlxFRProduct.Size = new System.Drawing.Size(945, 298);
            this.FlxFRProduct.StyleInfo = resources.GetString("FlxFRProduct.StyleInfo");
            this.FlxFRProduct.TabIndex = 11;
            this.FlxFRProduct.Tag = "SSSNNNOOOO";
            this.FlxFRProduct.Click += new System.EventHandler(this.FlxFRProduct_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DTP5);
            this.groupBox1.Controls.Add(this.DTP4);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.TxtRequestNo);
            this.groupBox1.Controls.Add(this.LblRequestNo);
            this.groupBox1.Controls.Add(this.DTP);
            this.groupBox1.Controls.Add(this.LblReqDate);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblLocationCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(955, 65);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // DTP5
            // 
            this.DTP5.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP5.Location = new System.Drawing.Point(677, 33);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(79, 20);
            this.DTP5.TabIndex = 418;
            // 
            // DTP4
            // 
            this.DTP4.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP4.Location = new System.Drawing.Point(529, 35);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(79, 20);
            this.DTP4.TabIndex = 417;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(465, 35);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(57, 15);
            this.label1.TabIndex = 415;
            this.label1.Text = "From Dt :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(628, 35);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(42, 15);
            this.label2.TabIndex = 416;
            this.label2.Text = "To Dt :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.Location = new System.Drawing.Point(208, 39);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(108, 20);
            this.TxtAccYear.TabIndex = 10;
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtRequestNo.Location = new System.Drawing.Point(112, 39);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.Size = new System.Drawing.Size(97, 20);
            this.TxtRequestNo.TabIndex = 9;
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Location = new System.Drawing.Point(52, 42);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(54, 13);
            this.LblRequestNo.TabIndex = 8;
            this.LblRequestNo.Text = "Entry No :";
            // 
            // DTP
            // 
            this.DTP.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP.Location = new System.Drawing.Point(528, 13);
            this.DTP.Name = "DTP";
            this.DTP.Size = new System.Drawing.Size(81, 20);
            this.DTP.TabIndex = 6;
            // 
            // LblReqDate
            // 
            this.LblReqDate.AutoSize = true;
            this.LblReqDate.Location = new System.Drawing.Point(483, 16);
            this.LblReqDate.Name = "LblReqDate";
            this.LblReqDate.Size = new System.Drawing.Size(39, 13);
            this.LblReqDate.TabIndex = 5;
            this.LblReqDate.Text = " Date :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.Location = new System.Drawing.Point(208, 13);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(202, 20);
            this.TxtLocationName.TabIndex = 2;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(112, 13);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(97, 20);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLocationCode
            // 
            this.LblLocationCode.AutoSize = true;
            this.LblLocationCode.Location = new System.Drawing.Point(24, 16);
            this.LblLocationCode.Name = "LblLocationCode";
            this.LblLocationCode.Size = new System.Drawing.Size(82, 13);
            this.LblLocationCode.TabIndex = 0;
            this.LblLocationCode.Text = "Location Code :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxSFRProduct);
            this.Edit.Controls.Add(this.groupBox4);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(961, 455);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSFRProduct
            // 
            this.FlxSFRProduct.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxSFRProduct.AutoGenerateColumns = false;
            this.FlxSFRProduct.ColumnInfo = resources.GetString("FlxSFRProduct.ColumnInfo");
            this.FlxSFRProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxSFRProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFRProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFRProduct.Location = new System.Drawing.Point(77, 90);
            this.FlxSFRProduct.Name = "FlxSFRProduct";
            this.FlxSFRProduct.Rows.Count = 2;
            this.FlxSFRProduct.Rows.DefaultSize = 20;
            this.FlxSFRProduct.Size = new System.Drawing.Size(839, 346);
            this.FlxSFRProduct.StyleInfo = resources.GetString("FlxSFRProduct.StyleInfo");
            this.FlxSFRProduct.TabIndex = 11;
            this.FlxSFRProduct.Tag = "";
            this.FlxSFRProduct.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSFRProduct_MouseClick);
            // 
            // groupBox4
            // 
            this.groupBox4.Controls.Add(this.BtnGet);
            this.groupBox4.Controls.Add(this.BtnShowAll);
            this.groupBox4.Controls.Add(this.DTP2);
            this.groupBox4.Controls.Add(this.DTP1);
            this.groupBox4.Controls.Add(this.LblFrom);
            this.groupBox4.Controls.Add(this.LblTo);
            this.groupBox4.Controls.Add(this.TxtSRequestNo);
            this.groupBox4.Controls.Add(this.LblS);
            this.groupBox4.Controls.Add(this.TxtSLocName);
            this.groupBox4.Controls.Add(this.TxtSLocCode);
            this.groupBox4.Controls.Add(this.lblSLocCode);
            this.groupBox4.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox4.Location = new System.Drawing.Point(3, 3);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(955, 71);
            this.groupBox4.TabIndex = 0;
            this.groupBox4.TabStop = false;
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(769, 13);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(71, 34);
            this.BtnGet.TabIndex = 416;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(850, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(97, 34);
            this.BtnShowAll.TabIndex = 415;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(661, 10);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 414;
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(513, 10);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 413;
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(449, 14);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(57, 15);
            this.LblFrom.TabIndex = 411;
            this.LblFrom.Text = "From Dt :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(612, 14);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(42, 15);
            this.LblTo.TabIndex = 412;
            this.LblTo.Text = "To Dt :";
            // 
            // TxtSRequestNo
            // 
            this.TxtSRequestNo.Location = new System.Drawing.Point(131, 42);
            this.TxtSRequestNo.Name = "TxtSRequestNo";
            this.TxtSRequestNo.Size = new System.Drawing.Size(157, 20);
            this.TxtSRequestNo.TabIndex = 10;
            this.TxtSRequestNo.DoubleClick += new System.EventHandler(this.TxtSRequestNo_DoubleClick);
            this.TxtSRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRequestNo_KeyDown);
            this.TxtSRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRequestNo_KeyPress);
            // 
            // LblS
            // 
            this.LblS.AutoSize = true;
            this.LblS.Location = new System.Drawing.Point(71, 45);
            this.LblS.Name = "LblS";
            this.LblS.Size = new System.Drawing.Size(54, 13);
            this.LblS.TabIndex = 9;
            this.LblS.Text = "Entry No :";
            // 
            // TxtSLocName
            // 
            this.TxtSLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSLocName.Location = new System.Drawing.Point(227, 13);
            this.TxtSLocName.Name = "TxtSLocName";
            this.TxtSLocName.Size = new System.Drawing.Size(202, 20);
            this.TxtSLocName.TabIndex = 8;
            // 
            // TxtSLocCode
            // 
            this.TxtSLocCode.Location = new System.Drawing.Point(131, 13);
            this.TxtSLocCode.Name = "TxtSLocCode";
            this.TxtSLocCode.Size = new System.Drawing.Size(97, 20);
            this.TxtSLocCode.TabIndex = 7;
            this.TxtSLocCode.DoubleClick += new System.EventHandler(this.TxtSLocCode_DoubleClick);
            this.TxtSLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocCode_KeyDown);
            this.TxtSLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocCode_KeyPress);
            // 
            // lblSLocCode
            // 
            this.lblSLocCode.AutoSize = true;
            this.lblSLocCode.Location = new System.Drawing.Point(43, 16);
            this.lblSLocCode.Name = "lblSLocCode";
            this.lblSLocCode.Size = new System.Drawing.Size(82, 13);
            this.lblSLocCode.TabIndex = 6;
            this.lblSLocCode.Text = "Location Code :";
            // 
            // FrmPlanVsActual
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(969, 481);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPlanVsActual";
            this.Text = "Plan Vs Actual";
            this.Load += new System.EventHandler(this.FrmPlanVsActual_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxFRProduct)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFRProduct)).EndInit();
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DTP;
        private System.Windows.Forms.Label LblReqDate;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLocationCode;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxFRProduct;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.Label LblReqBy;
        private System.Windows.Forms.TextBox TxtReqBy;
        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.TextBox TxtSLocName;
        private System.Windows.Forms.TextBox TxtSLocCode;
        private System.Windows.Forms.Label lblSLocCode;
        private System.Windows.Forms.TextBox TxtSRequestNo;
        private System.Windows.Forms.Label LblS;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShowAll;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSFRProduct;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
    }
}