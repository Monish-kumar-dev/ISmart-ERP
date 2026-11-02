namespace SWOT_MFG
{
    partial class FrmFinalProductIssue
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFinalProductIssue));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.LblIssueBy = new System.Windows.Forms.Label();
            this.TxtIssueBy = new System.Windows.Forms.TextBox();
            this.LblReqBy = new System.Windows.Forms.Label();
            this.TxtReqBy = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxFIProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP = new System.Windows.Forms.DateTimePicker();
            this.LblIssueDate = new System.Windows.Forms.Label();
            this.TxtRequestDate = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtIssueNo = new System.Windows.Forms.TextBox();
            this.LblIssueNo = new System.Windows.Forms.Label();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocationCode = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSFIProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSIssueNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtSLocName = new System.Windows.Forms.TextBox();
            this.TxtSLocCode = new System.Windows.Forms.TextBox();
            this.lblSLocCode = new System.Windows.Forms.Label();
            this.TxtSItemName = new System.Windows.Forms.TextBox();
            this.TxtSItemCode = new System.Windows.Forms.TextBox();
            this.LblSItemCode = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxFIProduct)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFIProduct)).BeginInit();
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
            this.tabControl1.Size = new System.Drawing.Size(877, 445);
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
            this.Add.Size = new System.Drawing.Size(869, 419);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.LblIssueBy);
            this.groupBox3.Controls.Add(this.TxtIssueBy);
            this.groupBox3.Controls.Add(this.LblReqBy);
            this.groupBox3.Controls.Add(this.TxtReqBy);
            this.groupBox3.Controls.Add(this.BtnCancel);
            this.groupBox3.Controls.Add(this.BtnSubmit);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox3.Location = new System.Drawing.Point(3, 336);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(863, 80);
            this.groupBox3.TabIndex = 3;
            this.groupBox3.TabStop = false;
            // 
            // LblIssueBy
            // 
            this.LblIssueBy.AutoSize = true;
            this.LblIssueBy.Location = new System.Drawing.Point(520, 19);
            this.LblIssueBy.Name = "LblIssueBy";
            this.LblIssueBy.Size = new System.Drawing.Size(56, 13);
            this.LblIssueBy.TabIndex = 262;
            this.LblIssueBy.Text = "Issue By  :";
            // 
            // TxtIssueBy
            // 
            this.TxtIssueBy.Location = new System.Drawing.Point(582, 16);
            this.TxtIssueBy.Name = "TxtIssueBy";
            this.TxtIssueBy.Size = new System.Drawing.Size(144, 20);
            this.TxtIssueBy.TabIndex = 261;
            this.TxtIssueBy.DoubleClick += new System.EventHandler(this.TxtIssueBy_DoubleClick);
            this.TxtIssueBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIssueBy_KeyDown);
            this.TxtIssueBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIssueBy_KeyPress);
            // 
            // LblReqBy
            // 
            this.LblReqBy.AutoSize = true;
            this.LblReqBy.Location = new System.Drawing.Point(33, 19);
            this.LblReqBy.Name = "LblReqBy";
            this.LblReqBy.Size = new System.Drawing.Size(71, 13);
            this.LblReqBy.TabIndex = 260;
            this.LblReqBy.Text = "Request By  :";
            // 
            // TxtReqBy
            // 
            this.TxtReqBy.Location = new System.Drawing.Point(110, 16);
            this.TxtReqBy.Name = "TxtReqBy";
            this.TxtReqBy.Size = new System.Drawing.Size(144, 20);
            this.TxtReqBy.TabIndex = 259;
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
            this.BtnCancel.Location = new System.Drawing.Point(375, 41);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 258;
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
            this.BtnSubmit.Location = new System.Drawing.Point(269, 41);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 257;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxFIProduct);
            this.groupBox2.Location = new System.Drawing.Point(3, 90);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(863, 246);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxFIProduct
            // 
            this.FlxFIProduct.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxFIProduct.AutoGenerateColumns = false;
            this.FlxFIProduct.BackColor = System.Drawing.SystemColors.ScrollBar;
            this.FlxFIProduct.ColumnInfo = resources.GetString("FlxFIProduct.ColumnInfo");
            this.FlxFIProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxFIProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFIProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxFIProduct.Location = new System.Drawing.Point(0, 13);
            this.FlxFIProduct.Name = "FlxFIProduct";
            this.FlxFIProduct.Rows.Count = 2;
            this.FlxFIProduct.Rows.DefaultSize = 20;
            this.FlxFIProduct.Size = new System.Drawing.Size(858, 230);
            this.FlxFIProduct.StyleInfo = resources.GetString("FlxFIProduct.StyleInfo");
            this.FlxFIProduct.TabIndex = 11;
            this.FlxFIProduct.Tag = "SS0NNN0";
            this.FlxFIProduct.LeaveCell += new System.EventHandler(this.FlxFIProduct_LeaveCell);
            this.FlxFIProduct.Click += new System.EventHandler(this.FlxFIProduct_Click);
            this.FlxFIProduct.DoubleClick += new System.EventHandler(this.FlxFIProduct_DoubleClick);
            this.FlxFIProduct.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxFIProduct_KeyDown);
            this.FlxFIProduct.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxFIProduct_KeyPress);
            this.FlxFIProduct.Leave += new System.EventHandler(this.FlxFIProduct_Leave);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DTP);
            this.groupBox1.Controls.Add(this.LblIssueDate);
            this.groupBox1.Controls.Add(this.TxtRequestDate);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.TxtIssueNo);
            this.groupBox1.Controls.Add(this.LblIssueNo);
            this.groupBox1.Controls.Add(this.TxtRequestNo);
            this.groupBox1.Controls.Add(this.LblRequestNo);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblLocationCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(863, 88);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // DTP
            // 
            this.DTP.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP.Location = new System.Drawing.Point(412, 37);
            this.DTP.Name = "DTP";
            this.DTP.Size = new System.Drawing.Size(81, 20);
            this.DTP.TabIndex = 13;
            // 
            // LblIssueDate
            // 
            this.LblIssueDate.AutoSize = true;
            this.LblIssueDate.Location = new System.Drawing.Point(342, 43);
            this.LblIssueDate.Name = "LblIssueDate";
            this.LblIssueDate.Size = new System.Drawing.Size(64, 13);
            this.LblIssueDate.TabIndex = 12;
            this.LblIssueDate.Text = "Issue Date :";
            // 
            // TxtRequestDate
            // 
            this.TxtRequestDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtRequestDate.Location = new System.Drawing.Point(204, 62);
            this.TxtRequestDate.Name = "TxtRequestDate";
            this.TxtRequestDate.Size = new System.Drawing.Size(108, 20);
            this.TxtRequestDate.TabIndex = 11;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.Location = new System.Drawing.Point(204, 37);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(108, 20);
            this.TxtAccYear.TabIndex = 10;
            // 
            // TxtIssueNo
            // 
            this.TxtIssueNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtIssueNo.Location = new System.Drawing.Point(108, 37);
            this.TxtIssueNo.Name = "TxtIssueNo";
            this.TxtIssueNo.Size = new System.Drawing.Size(97, 20);
            this.TxtIssueNo.TabIndex = 9;
            // 
            // LblIssueNo
            // 
            this.LblIssueNo.AutoSize = true;
            this.LblIssueNo.Location = new System.Drawing.Point(32, 40);
            this.LblIssueNo.Name = "LblIssueNo";
            this.LblIssueNo.Size = new System.Drawing.Size(55, 13);
            this.LblIssueNo.TabIndex = 8;
            this.LblIssueNo.Text = "Issue No :";
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRequestNo.Location = new System.Drawing.Point(108, 62);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.Size = new System.Drawing.Size(97, 20);
            this.TxtRequestNo.TabIndex = 7;
            this.TxtRequestNo.DoubleClick += new System.EventHandler(this.TxtRequestNo_DoubleClick);
            this.TxtRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRequestNo_KeyDown);
            this.TxtRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRequestNo_KeyPress);
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Location = new System.Drawing.Point(32, 63);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(70, 13);
            this.LblRequestNo.TabIndex = 6;
            this.LblRequestNo.Text = "Request No :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.Location = new System.Drawing.Point(204, 13);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(202, 20);
            this.TxtLocationName.TabIndex = 5;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(108, 13);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(97, 20);
            this.TxtLocationCode.TabIndex = 4;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLocationCode
            // 
            this.LblLocationCode.AutoSize = true;
            this.LblLocationCode.Location = new System.Drawing.Point(20, 16);
            this.LblLocationCode.Name = "LblLocationCode";
            this.LblLocationCode.Size = new System.Drawing.Size(82, 13);
            this.LblLocationCode.TabIndex = 3;
            this.LblLocationCode.Text = "Location Code :";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.TxtSItemName);
            this.Edit.Controls.Add(this.TxtSItemCode);
            this.Edit.Controls.Add(this.LblSItemCode);
            this.Edit.Controls.Add(this.FlxSFIProduct);
            this.Edit.Controls.Add(this.TxtSIssueNo);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.DTP2);
            this.Edit.Controls.Add(this.DTP1);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.TxtSLocName);
            this.Edit.Controls.Add(this.TxtSLocCode);
            this.Edit.Controls.Add(this.lblSLocCode);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(869, 419);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSFIProduct
            // 
            this.FlxSFIProduct.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxSFIProduct.AutoGenerateColumns = false;
            this.FlxSFIProduct.BackColor = System.Drawing.SystemColors.ScrollBar;
            this.FlxSFIProduct.ColumnInfo = resources.GetString("FlxSFIProduct.ColumnInfo");
            this.FlxSFIProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxSFIProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFIProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFIProduct.Location = new System.Drawing.Point(39, 95);
            this.FlxSFIProduct.Name = "FlxSFIProduct";
            this.FlxSFIProduct.Rows.Count = 2;
            this.FlxSFIProduct.Rows.DefaultSize = 20;
            this.FlxSFIProduct.Size = new System.Drawing.Size(759, 302);
            this.FlxSFIProduct.StyleInfo = resources.GetString("FlxSFIProduct.StyleInfo");
            this.FlxSFIProduct.TabIndex = 419;
            this.FlxSFIProduct.Tag = "";
            this.FlxSFIProduct.Click += new System.EventHandler(this.FlxSFIProduct_Click);
            // 
            // TxtSIssueNo
            // 
            this.TxtSIssueNo.Location = new System.Drawing.Point(108, 45);
            this.TxtSIssueNo.Name = "TxtSIssueNo";
            this.TxtSIssueNo.Size = new System.Drawing.Size(220, 20);
            this.TxtSIssueNo.TabIndex = 418;
            this.TxtSIssueNo.DoubleClick += new System.EventHandler(this.TxtSIssueNo_DoubleClick);
            this.TxtSIssueNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSIssueNo_KeyDown);
            this.TxtSIssueNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSIssueNo_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(47, 48);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 13);
            this.label2.TabIndex = 417;
            this.label2.Text = "Issue No :";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(584, 7);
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
            this.BtnShowAll.Location = new System.Drawing.Point(665, 7);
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
            this.DTP2.Location = new System.Drawing.Point(497, 42);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 414;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(497, 13);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 413;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(433, 17);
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
            this.LblTo.Location = new System.Drawing.Point(448, 44);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(42, 15);
            this.LblTo.TabIndex = 412;
            this.LblTo.Text = "To Dt :";
            // 
            // TxtSLocName
            // 
            this.TxtSLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSLocName.Location = new System.Drawing.Point(204, 16);
            this.TxtSLocName.Name = "TxtSLocName";
            this.TxtSLocName.Size = new System.Drawing.Size(202, 20);
            this.TxtSLocName.TabIndex = 8;
            // 
            // TxtSLocCode
            // 
            this.TxtSLocCode.Location = new System.Drawing.Point(108, 16);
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
            this.lblSLocCode.Location = new System.Drawing.Point(20, 19);
            this.lblSLocCode.Name = "lblSLocCode";
            this.lblSLocCode.Size = new System.Drawing.Size(82, 13);
            this.lblSLocCode.TabIndex = 6;
            this.lblSLocCode.Text = "Location Code :";
            // 
            // TxtSItemName
            // 
            this.TxtSItemName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSItemName.Location = new System.Drawing.Point(225, 72);
            this.TxtSItemName.Name = "TxtSItemName";
            this.TxtSItemName.Size = new System.Drawing.Size(181, 20);
            this.TxtSItemName.TabIndex = 422;
            // 
            // TxtSItemCode
            // 
            this.TxtSItemCode.Location = new System.Drawing.Point(108, 72);
            this.TxtSItemCode.Name = "TxtSItemCode";
            this.TxtSItemCode.Size = new System.Drawing.Size(118, 20);
            this.TxtSItemCode.TabIndex = 421;
            this.TxtSItemCode.DoubleClick += new System.EventHandler(this.TxtSItemCode_DoubleClick);
            this.TxtSItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSItemCode_KeyDown);
            this.TxtSItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSItemCode_KeyPress);
            // 
            // LblSItemCode
            // 
            this.LblSItemCode.AutoSize = true;
            this.LblSItemCode.Location = new System.Drawing.Point(41, 75);
            this.LblSItemCode.Name = "LblSItemCode";
            this.LblSItemCode.Size = new System.Drawing.Size(61, 13);
            this.LblSItemCode.TabIndex = 420;
            this.LblSItemCode.Text = "Item Code :";
            // 
            // FrmFinalProductIssue
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(877, 445);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFinalProductIssue";
            this.Text = "Final Product Issue";
            this.Load += new System.EventHandler(this.FrmFinalProductIssue_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxFIProduct)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFIProduct)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLocationCode;
        private System.Windows.Forms.TextBox TxtIssueNo;
        private System.Windows.Forms.Label LblIssueNo;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.TextBox TxtRequestDate;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.DateTimePicker DTP;
        private System.Windows.Forms.Label LblIssueDate;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label LblReqBy;
        private System.Windows.Forms.TextBox TxtReqBy;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblIssueBy;
        private System.Windows.Forms.TextBox TxtIssueBy;
        private System.Windows.Forms.TextBox TxtSLocName;
        private System.Windows.Forms.TextBox TxtSLocCode;
        private System.Windows.Forms.Label lblSLocCode;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtSIssueNo;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxFIProduct;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSFIProduct;
        private System.Windows.Forms.TextBox TxtSItemName;
        private System.Windows.Forms.TextBox TxtSItemCode;
        private System.Windows.Forms.Label LblSItemCode;
    }
}