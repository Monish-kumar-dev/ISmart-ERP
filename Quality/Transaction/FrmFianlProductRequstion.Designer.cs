namespace SWOT_MFG
{
    partial class FrmFianlProductRequstion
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmFianlProductRequstion));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.DTP = new System.Windows.Forms.DateTimePicker();
            this.LblReqDate = new System.Windows.Forms.Label();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocationCode = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxFRProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.TxtRemarks = new System.Windows.Forms.RichTextBox();
            this.LblRemarks = new System.Windows.Forms.Label();
            this.LblReqBy = new System.Windows.Forms.Label();
            this.TxtReqBy = new System.Windows.Forms.TextBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.Edit = new System.Windows.Forms.TabPage();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.TxtSItemName = new System.Windows.Forms.TextBox();
            this.TxtSItemCode = new System.Windows.Forms.TextBox();
            this.LblSItemCode = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.FlxSFRProduct = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtSRequestNo = new System.Windows.Forms.TextBox();
            this.LblS = new System.Windows.Forms.Label();
            this.TxtSLocName = new System.Windows.Forms.TextBox();
            this.TxtSLocCode = new System.Windows.Forms.TextBox();
            this.lblSLocCode = new System.Windows.Forms.Label();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxFRProduct)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFRProduct)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.DTP);
            this.groupBox1.Controls.Add(this.LblReqDate);
            this.groupBox1.Controls.Add(this.TxtRequestNo);
            this.groupBox1.Controls.Add(this.LblRequestNo);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblLocationCode);
            this.groupBox1.Location = new System.Drawing.Point(5, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(800, 68);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.Location = new System.Drawing.Point(208, 40);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(108, 20);
            this.TxtAccYear.TabIndex = 7;
            // 
            // DTP
            // 
            this.DTP.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP.Location = new System.Drawing.Point(412, 40);
            this.DTP.Name = "DTP";
            this.DTP.Size = new System.Drawing.Size(81, 20);
            this.DTP.TabIndex = 6;
            // 
            // LblReqDate
            // 
            this.LblReqDate.AutoSize = true;
            this.LblReqDate.Location = new System.Drawing.Point(331, 43);
            this.LblReqDate.Name = "LblReqDate";
            this.LblReqDate.Size = new System.Drawing.Size(79, 13);
            this.LblReqDate.TabIndex = 5;
            this.LblReqDate.Text = "Request Date :";
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtRequestNo.Location = new System.Drawing.Point(112, 40);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.Size = new System.Drawing.Size(97, 20);
            this.TxtRequestNo.TabIndex = 4;
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Location = new System.Drawing.Point(36, 43);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(70, 13);
            this.LblRequestNo.TabIndex = 3;
            this.LblRequestNo.Text = "Request No :";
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
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxFRProduct);
            this.groupBox2.Location = new System.Drawing.Point(3, 73);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(802, 245);
            this.groupBox2.TabIndex = 1;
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
            this.FlxFRProduct.Location = new System.Drawing.Point(5, 12);
            this.FlxFRProduct.Name = "FlxFRProduct";
            this.FlxFRProduct.Rows.Count = 2;
            this.FlxFRProduct.Rows.DefaultSize = 20;
            this.FlxFRProduct.Size = new System.Drawing.Size(791, 224);
            this.FlxFRProduct.StyleInfo = resources.GetString("FlxFRProduct.StyleInfo");
            this.FlxFRProduct.TabIndex = 10;
            this.FlxFRProduct.Tag = "SS0NN0";
            this.FlxFRProduct.LeaveCell += new System.EventHandler(this.FlxFRProduct_LeaveCell);
            this.FlxFRProduct.DoubleClick += new System.EventHandler(this.FlxFRProduct_DoubleClick);
            this.FlxFRProduct.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxFRProduct_KeyDown);
            this.FlxFRProduct.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlxFRProduct_KeyPress);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.TxtRemarks);
            this.groupBox3.Controls.Add(this.LblRemarks);
            this.groupBox3.Controls.Add(this.LblReqBy);
            this.groupBox3.Controls.Add(this.TxtReqBy);
            this.groupBox3.Controls.Add(this.BtnCancel);
            this.groupBox3.Controls.Add(this.BtnSubmit);
            this.groupBox3.Location = new System.Drawing.Point(3, 321);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(802, 94);
            this.groupBox3.TabIndex = 2;
            this.groupBox3.TabStop = false;
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.Location = new System.Drawing.Point(88, 16);
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(405, 30);
            this.TxtRemarks.TabIndex = 262;
            this.TxtRemarks.Text = "";
            // 
            // LblRemarks
            // 
            this.LblRemarks.AutoSize = true;
            this.LblRemarks.Location = new System.Drawing.Point(24, 19);
            this.LblRemarks.Name = "LblRemarks";
            this.LblRemarks.Size = new System.Drawing.Size(58, 13);
            this.LblRemarks.TabIndex = 261;
            this.LblRemarks.Text = "Remarks  :";
            // 
            // LblReqBy
            // 
            this.LblReqBy.AutoSize = true;
            this.LblReqBy.Location = new System.Drawing.Point(520, 19);
            this.LblReqBy.Name = "LblReqBy";
            this.LblReqBy.Size = new System.Drawing.Size(71, 13);
            this.LblReqBy.TabIndex = 260;
            this.LblReqBy.Text = "Request By  :";
            // 
            // TxtReqBy
            // 
            this.TxtReqBy.Location = new System.Drawing.Point(592, 16);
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
            this.BtnCancel.Location = new System.Drawing.Point(375, 52);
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
            this.BtnSubmit.Location = new System.Drawing.Point(269, 52);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 257;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(819, 441);
            this.tabControl1.TabIndex = 3;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Controls.Add(this.groupBox3);
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(811, 415);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.btnRefresh);
            this.Edit.Controls.Add(this.TxtSItemName);
            this.Edit.Controls.Add(this.TxtSItemCode);
            this.Edit.Controls.Add(this.LblSItemCode);
            this.Edit.Controls.Add(this.DTP2);
            this.Edit.Controls.Add(this.DTP1);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.FlxSFRProduct);
            this.Edit.Controls.Add(this.TxtSRequestNo);
            this.Edit.Controls.Add(this.LblS);
            this.Edit.Controls.Add(this.TxtSLocName);
            this.Edit.Controls.Add(this.TxtSLocCode);
            this.Edit.Controls.Add(this.lblSLocCode);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(811, 415);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // btnRefresh
            // 
            this.btnRefresh.BackColor = System.Drawing.Color.White;
            this.btnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("btnRefresh.BackgroundImage")));
            this.btnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnRefresh.ForeColor = System.Drawing.Color.White;
            this.btnRefresh.Location = new System.Drawing.Point(687, 46);
            this.btnRefresh.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(97, 34);
            this.btnRefresh.TabIndex = 414;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.UseVisualStyleBackColor = false;
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // TxtSItemName
            // 
            this.TxtSItemName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSItemName.Location = new System.Drawing.Point(227, 72);
            this.TxtSItemName.Name = "TxtSItemName";
            this.TxtSItemName.Size = new System.Drawing.Size(181, 20);
            this.TxtSItemName.TabIndex = 413;
            // 
            // TxtSItemCode
            // 
            this.TxtSItemCode.Location = new System.Drawing.Point(110, 72);
            this.TxtSItemCode.Name = "TxtSItemCode";
            this.TxtSItemCode.Size = new System.Drawing.Size(118, 20);
            this.TxtSItemCode.TabIndex = 412;
            this.TxtSItemCode.DoubleClick += new System.EventHandler(this.TxtSItemCode_DoubleClick);
            this.TxtSItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSItemCode_KeyDown);
            this.TxtSItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSItemCode_KeyPress);
            // 
            // LblSItemCode
            // 
            this.LblSItemCode.AutoSize = true;
            this.LblSItemCode.Location = new System.Drawing.Point(43, 75);
            this.LblSItemCode.Name = "LblSItemCode";
            this.LblSItemCode.Size = new System.Drawing.Size(61, 13);
            this.LblSItemCode.TabIndex = 411;
            this.LblSItemCode.Text = "Item Code :";
            this.LblSItemCode.Click += new System.EventHandler(this.label1_Click);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(493, 42);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 410;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(493, 15);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 409;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(429, 19);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(57, 15);
            this.LblFrom.TabIndex = 407;
            this.LblFrom.Text = "From Dt :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(444, 46);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(42, 15);
            this.LblTo.TabIndex = 408;
            this.LblTo.Text = "To Dt :";
            // 
            // FlxSFRProduct
            // 
            this.FlxSFRProduct.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Rows;
            this.FlxSFRProduct.AutoGenerateColumns = false;
            this.FlxSFRProduct.ColumnInfo = resources.GetString("FlxSFRProduct.ColumnInfo");
            this.FlxSFRProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxSFRProduct.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFRProduct.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSFRProduct.Location = new System.Drawing.Point(25, 98);
            this.FlxSFRProduct.Name = "FlxSFRProduct";
            this.FlxSFRProduct.Rows.Count = 2;
            this.FlxSFRProduct.Rows.DefaultSize = 20;
            this.FlxSFRProduct.Size = new System.Drawing.Size(759, 299);
            this.FlxSFRProduct.StyleInfo = resources.GetString("FlxSFRProduct.StyleInfo");
            this.FlxSFRProduct.TabIndex = 10;
            this.FlxSFRProduct.Tag = "";
            this.FlxSFRProduct.Click += new System.EventHandler(this.FlxSFRProduct_Click);
            // 
            // TxtSRequestNo
            // 
            this.TxtSRequestNo.Location = new System.Drawing.Point(110, 45);
            this.TxtSRequestNo.Name = "TxtSRequestNo";
            this.TxtSRequestNo.Size = new System.Drawing.Size(220, 20);
            this.TxtSRequestNo.TabIndex = 7;
            this.TxtSRequestNo.DoubleClick += new System.EventHandler(this.TxtSRequestNo_DoubleClick);
            this.TxtSRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRequestNo_KeyDown);
            this.TxtSRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRequestNo_KeyPress);
            // 
            // LblS
            // 
            this.LblS.AutoSize = true;
            this.LblS.Location = new System.Drawing.Point(34, 48);
            this.LblS.Name = "LblS";
            this.LblS.Size = new System.Drawing.Size(70, 13);
            this.LblS.TabIndex = 6;
            this.LblS.Text = "Request No :";
            // 
            // TxtSLocName
            // 
            this.TxtSLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSLocName.Location = new System.Drawing.Point(206, 18);
            this.TxtSLocName.Name = "TxtSLocName";
            this.TxtSLocName.Size = new System.Drawing.Size(202, 20);
            this.TxtSLocName.TabIndex = 5;
            // 
            // TxtSLocCode
            // 
            this.TxtSLocCode.Location = new System.Drawing.Point(110, 18);
            this.TxtSLocCode.Name = "TxtSLocCode";
            this.TxtSLocCode.Size = new System.Drawing.Size(97, 20);
            this.TxtSLocCode.TabIndex = 4;
            this.TxtSLocCode.DoubleClick += new System.EventHandler(this.TxtSLocCode_DoubleClick);
            this.TxtSLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocCode_KeyDown);
            this.TxtSLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocCode_KeyPress);
            // 
            // lblSLocCode
            // 
            this.lblSLocCode.AutoSize = true;
            this.lblSLocCode.Location = new System.Drawing.Point(22, 21);
            this.lblSLocCode.Name = "lblSLocCode";
            this.lblSLocCode.Size = new System.Drawing.Size(82, 13);
            this.lblSLocCode.TabIndex = 3;
            this.lblSLocCode.Text = "Location Code :";
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(606, 9);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(71, 34);
            this.BtnGet.TabIndex = 264;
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
            this.BtnShowAll.Location = new System.Drawing.Point(687, 9);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(97, 34);
            this.BtnShowAll.TabIndex = 263;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmFianlProductRequstion
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(821, 441);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmFianlProductRequstion";
            this.Text = "Final Product Request";
            this.Load += new System.EventHandler(this.FrmFianlProductRequstion_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxFRProduct)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSFRProduct)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DTP;
        private System.Windows.Forms.Label LblReqDate;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLocationCode;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxFRProduct;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.RichTextBox TxtRemarks;
        private System.Windows.Forms.Label LblRemarks;
        private System.Windows.Forms.Label LblReqBy;
        private System.Windows.Forms.TextBox TxtReqBy;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtSLocName;
        private System.Windows.Forms.TextBox TxtSLocCode;
        private System.Windows.Forms.Label lblSLocCode;
        private System.Windows.Forms.TextBox TxtSRequestNo;
        private System.Windows.Forms.Label LblS;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSFRProduct;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.TextBox TxtSItemName;
        private System.Windows.Forms.TextBox TxtSItemCode;
        private System.Windows.Forms.Label LblSItemCode;
        private System.Windows.Forms.Button btnRefresh;
    }
}