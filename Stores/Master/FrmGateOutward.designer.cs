namespace SWOT_MFG
{
    partial class FrmGateOutward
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGateOutward));
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.GridRelease = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtvendorName = new System.Windows.Forms.TextBox();
            this.lblhelp = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.TxtGRNTime = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtOutwardDate = new System.Windows.Forms.TextBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblOutwardNo = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtOutwardNo = new System.Windows.Forms.TextBox();
            this.LblOutwardDate = new System.Windows.Forms.Label();
            this.lblRemarks = new System.Windows.Forms.Label();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label12 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.TxtdriverName = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtvehicleNo = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label9 = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.Dtp6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblSCostCenterCode = new System.Windows.Forms.Label();
            this.TxtSCostCenterCode = new System.Windows.Forms.TextBox();
            this.GrdEditGateOutwars = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Btnshowall = new System.Windows.Forms.Button();
            this.BtnGet1 = new System.Windows.Forms.Button();
            this.txtLocation1 = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.txtVendorName1 = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtsVendorCode = new System.Windows.Forms.TextBox();
            this.TxtsLocationCode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).BeginInit();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGateOutwars)).BeginInit();
            this.SuspendLayout();
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Select",
            "Subcontractor DC",
            "Returnable DC",
            "Invoice"});
            this.CmbType.Location = new System.Drawing.Point(104, 61);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(170, 23);
            this.CmbType.TabIndex = 1;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(62, 65);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 2;
            this.label1.Text = "Type :";
            // 
            // GridRelease
            // 
            this.GridRelease.BackColor = System.Drawing.Color.White;
            this.GridRelease.ColumnInfo = resources.GetString("GridRelease.ColumnInfo");
            this.GridRelease.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridRelease.Location = new System.Drawing.Point(7, 124);
            this.GridRelease.Name = "GridRelease";
            this.GridRelease.Rows.Count = 2;
            this.GridRelease.Rows.DefaultSize = 20;
            this.GridRelease.Size = new System.Drawing.Size(1109, 270);
            this.GridRelease.StyleInfo = resources.GetString("GridRelease.StyleInfo");
            this.GridRelease.TabIndex = 9;
            this.GridRelease.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridRelease_MouseClick);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(104, 7);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(170, 21);
            this.TxtLocationCode.TabIndex = 0;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.TextChanged += new System.EventHandler(this.TxtLocationCode_TextChanged);
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(41, 10);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 15);
            this.label2.TabIndex = 12;
            this.label2.Text = "Location :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(9, 93);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(92, 15);
            this.label3.TabIndex = 14;
            this.label3.Text = "Vendor  Name :";
            // 
            // TxtvendorName
            // 
            this.TxtvendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvendorName.Location = new System.Drawing.Point(104, 92);
            this.TxtvendorName.Name = "TxtvendorName";
            this.TxtvendorName.Size = new System.Drawing.Size(170, 21);
            this.TxtvendorName.TabIndex = 16;
            this.TxtvendorName.TextChanged += new System.EventHandler(this.TxtvendorName_TextChanged);
            this.TxtvendorName.DoubleClick += new System.EventHandler(this.TxtvendorName_DoubleClick);
            this.TxtvendorName.Enter += new System.EventHandler(this.TxtvendorName_Enter);
            this.TxtvendorName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtvendorName_KeyDown);
            this.TxtvendorName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtvendorName_KeyPress);
            this.TxtvendorName.Leave += new System.EventHandler(this.TxtvendorName_Leave);
            // 
            // lblhelp
            // 
            this.lblhelp.AutoSize = true;
            this.lblhelp.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp.Location = new System.Drawing.Point(280, 9);
            this.lblhelp.Name = "lblhelp";
            this.lblhelp.Size = new System.Drawing.Size(58, 15);
            this.lblhelp.TabIndex = 161;
            this.lblhelp.Text = "Press F1 ";
            this.lblhelp.Visible = false;
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(280, 95);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(58, 15);
            this.lblhelp1.TabIndex = 162;
            this.lblhelp1.Text = "Press F1 ";
            this.lblhelp1.Visible = false;
            // 
            // TxtGRNTime
            // 
            this.TxtGRNTime.AcceptsReturn = true;
            this.TxtGRNTime.BackColor = System.Drawing.Color.LightGray;
            this.TxtGRNTime.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGRNTime.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGRNTime.Enabled = false;
            this.TxtGRNTime.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGRNTime.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGRNTime.Location = new System.Drawing.Point(834, 34);
            this.TxtGRNTime.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtGRNTime.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtGRNTime.MaxLength = 100;
            this.TxtGRNTime.Name = "TxtGRNTime";
            this.TxtGRNTime.ReadOnly = true;
            this.TxtGRNTime.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGRNTime.Size = new System.Drawing.Size(74, 23);
            this.TxtGRNTime.TabIndex = 187;
            this.TxtGRNTime.Tag = "";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(192, 35);
            this.TxtAccYear.MaxLength = 25;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(82, 20);
            this.TxtAccYear.TabIndex = 186;
            this.TxtAccYear.Tag = "S Cost Category Code";
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(816, 34);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 23);
            this.DTP1.TabIndex = 185;
            this.DTP1.Value = new System.DateTime(2011, 12, 6, 0, 0, 0, 0);
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtOutwardDate
            // 
            this.TxtOutwardDate.AcceptsReturn = true;
            this.TxtOutwardDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtOutwardDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOutwardDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtOutwardDate.Enabled = false;
            this.TxtOutwardDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOutwardDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtOutwardDate.Location = new System.Drawing.Point(722, 34);
            this.TxtOutwardDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtOutwardDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtOutwardDate.MaxLength = 100;
            this.TxtOutwardDate.Multiline = true;
            this.TxtOutwardDate.Name = "TxtOutwardDate";
            this.TxtOutwardDate.ReadOnly = true;
            this.TxtOutwardDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtOutwardDate.Size = new System.Drawing.Size(95, 22);
            this.TxtOutwardDate.TabIndex = 180;
            this.TxtOutwardDate.Tag = "D Outward Date";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(280, 35);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 182;
            this.LblS2.Text = "*";
            // 
            // LblOutwardNo
            // 
            this.LblOutwardNo.AutoSize = true;
            this.LblOutwardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOutwardNo.Location = new System.Drawing.Point(23, 38);
            this.LblOutwardNo.Name = "LblOutwardNo";
            this.LblOutwardNo.Size = new System.Drawing.Size(78, 15);
            this.LblOutwardNo.TabIndex = 181;
            this.LblOutwardNo.Text = "Outward No :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(912, 38);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 184;
            this.label4.Text = "*";
            // 
            // TxtOutwardNo
            // 
            this.TxtOutwardNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtOutwardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOutwardNo.Enabled = false;
            this.TxtOutwardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOutwardNo.Location = new System.Drawing.Point(104, 35);
            this.TxtOutwardNo.MaxLength = 25;
            this.TxtOutwardNo.Name = "TxtOutwardNo";
            this.TxtOutwardNo.Size = new System.Drawing.Size(89, 20);
            this.TxtOutwardNo.TabIndex = 1;
            this.TxtOutwardNo.Tag = "S Outward No";
            // 
            // LblOutwardDate
            // 
            this.LblOutwardDate.AutoSize = true;
            this.LblOutwardDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOutwardDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblOutwardDate.Location = new System.Drawing.Point(631, 38);
            this.LblOutwardDate.Name = "LblOutwardDate";
            this.LblOutwardDate.Size = new System.Drawing.Size(88, 15);
            this.LblOutwardDate.TabIndex = 183;
            this.LblOutwardDate.Text = "Outward Date :";
            // 
            // lblRemarks
            // 
            this.lblRemarks.AutoSize = true;
            this.lblRemarks.Location = new System.Drawing.Point(700, 420);
            this.lblRemarks.Name = "lblRemarks";
            this.lblRemarks.Size = new System.Drawing.Size(63, 15);
            this.lblRemarks.TabIndex = 188;
            this.lblRemarks.Text = "Remarks :";
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.Color.White;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Location = new System.Drawing.Point(766, 417);
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(280, 21);
            this.TxtRemarks.TabIndex = 189;
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(1, 1);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(1131, 494);
            this.tabControl1.TabIndex = 190;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label12);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.TxtdriverName);
            this.Add.Controls.Add(this.label10);
            this.Add.Controls.Add(this.TxtvehicleNo);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.TxtOutwardNo);
            this.Add.Controls.Add(this.TxtRemarks);
            this.Add.Controls.Add(this.lblRemarks);
            this.Add.Controls.Add(this.CmbType);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GridRelease);
            this.Add.Controls.Add(this.TxtGRNTime);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtOutwardDate);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.LblOutwardDate);
            this.Add.Controls.Add(this.lblhelp);
            this.Add.Controls.Add(this.LblOutwardNo);
            this.Add.Controls.Add(this.lblhelp1);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.TxtvendorName);
            this.Add.Controls.Add(this.BtnGet);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.BtnRefresh);
            this.Add.Controls.Add(this.TxtVendorCode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1123, 466);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(898, 95);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(12, 15);
            this.label12.TabIndex = 196;
            this.label12.Text = "*";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(540, 94);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(12, 15);
            this.label11.TabIndex = 195;
            this.label11.Text = "*";
            // 
            // TxtdriverName
            // 
            this.TxtdriverName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtdriverName.Location = new System.Drawing.Point(659, 92);
            this.TxtdriverName.Name = "TxtdriverName";
            this.TxtdriverName.Size = new System.Drawing.Size(235, 21);
            this.TxtdriverName.TabIndex = 193;
            this.TxtdriverName.Tag = "S Driver Name";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Location = new System.Drawing.Point(573, 94);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(82, 15);
            this.label10.TabIndex = 192;
            this.label10.Text = "Driver Name :";
            // 
            // TxtvehicleNo
            // 
            this.TxtvehicleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtvehicleNo.Location = new System.Drawing.Point(408, 91);
            this.TxtvehicleNo.Name = "TxtvehicleNo";
            this.TxtvehicleNo.Size = new System.Drawing.Size(129, 21);
            this.TxtvehicleNo.TabIndex = 191;
            this.TxtvehicleNo.Tag = "S Vehicle No";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(336, 94);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(70, 15);
            this.label5.TabIndex = 190;
            this.label5.Text = "Vehicle no :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.Black;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(465, 420);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.Black;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(544, 420);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.Black;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(913, 85);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 8;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.Black;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(991, 85);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 10;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Location = new System.Drawing.Point(104, 92);
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.Size = new System.Drawing.Size(128, 21);
            this.TxtVendorCode.TabIndex = 194;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.label9);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.Dtp6);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblSCostCenterCode);
            this.Edit.Controls.Add(this.TxtSCostCenterCode);
            this.Edit.Controls.Add(this.GrdEditGateOutwars);
            this.Edit.Controls.Add(this.Btnshowall);
            this.Edit.Controls.Add(this.BtnGet1);
            this.Edit.Controls.Add(this.txtLocation1);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.txtVendorName1);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.TxtsVendorCode);
            this.Edit.Controls.Add(this.TxtsLocationCode);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1123, 466);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(407, 57);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(58, 15);
            this.label9.TabIndex = 431;
            this.label9.Text = "Press F1 ";
            this.label9.Visible = false;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(653, 60);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(42, 15);
            this.LblTo.TabIndex = 429;
            this.LblTo.Text = "To Dt :";
            // 
            // Dtp6
            // 
            this.Dtp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Dtp6.Location = new System.Drawing.Point(773, 57);
            this.Dtp6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Dtp6.Name = "Dtp6";
            this.Dtp6.Size = new System.Drawing.Size(19, 21);
            this.Dtp6.TabIndex = 430;
            this.Dtp6.ValueChanged += new System.EventHandler(this.Dtp6_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(702, 57);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(74, 21);
            this.TxtTo.TabIndex = 428;
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(499, 60);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(57, 15);
            this.LblFrom.TabIndex = 426;
            this.LblFrom.Text = "From Dt :";
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(634, 57);
            this.DTP3.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 21);
            this.DTP3.TabIndex = 427;
            this.DTP3.TabStop = false;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(561, 57);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(74, 21);
            this.TxtFrom.TabIndex = 425;
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblSCostCenterCode
            // 
            this.LblSCostCenterCode.AutoSize = true;
            this.LblSCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCostCenterCode.Location = new System.Drawing.Point(167, 59);
            this.LblSCostCenterCode.Name = "LblSCostCenterCode";
            this.LblSCostCenterCode.Size = new System.Drawing.Size(78, 15);
            this.LblSCostCenterCode.TabIndex = 173;
            this.LblSCostCenterCode.Text = "Outward No :";
            // 
            // TxtSCostCenterCode
            // 
            this.TxtSCostCenterCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCostCenterCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCostCenterCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCostCenterCode.Location = new System.Drawing.Point(247, 57);
            this.TxtSCostCenterCode.MaxLength = 50;
            this.TxtSCostCenterCode.Name = "TxtSCostCenterCode";
            this.TxtSCostCenterCode.Size = new System.Drawing.Size(154, 21);
            this.TxtSCostCenterCode.TabIndex = 172;
            this.TxtSCostCenterCode.Tag = "";
            this.TxtSCostCenterCode.DoubleClick += new System.EventHandler(this.TxtSCostCenterCode_DoubleClick);
            this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
            this.TxtSCostCenterCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCostCenterCode_KeyDown);
            this.TxtSCostCenterCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCostCenterCode_KeyPress);
            this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
            // 
            // GrdEditGateOutwars
            // 
            this.GrdEditGateOutwars.BackColor = System.Drawing.Color.White;
            this.GrdEditGateOutwars.ColumnInfo = resources.GetString("GrdEditGateOutwars.ColumnInfo");
            this.GrdEditGateOutwars.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdEditGateOutwars.Location = new System.Drawing.Point(151, 102);
            this.GrdEditGateOutwars.Name = "GrdEditGateOutwars";
            this.GrdEditGateOutwars.Rows.Count = 2;
            this.GrdEditGateOutwars.Rows.DefaultSize = 19;
            this.GrdEditGateOutwars.Size = new System.Drawing.Size(761, 327);
            this.GrdEditGateOutwars.StyleInfo = resources.GetString("GrdEditGateOutwars.StyleInfo");
            this.GrdEditGateOutwars.TabIndex = 171;
            this.GrdEditGateOutwars.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.GrdEditGateOutwars_AfterSort);
            this.GrdEditGateOutwars.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEditGateOutwars_MouseClick);
            // 
            // Btnshowall
            // 
            this.Btnshowall.BackColor = System.Drawing.Color.Black;
            this.Btnshowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnshowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnshowall.ForeColor = System.Drawing.Color.White;
            this.Btnshowall.Location = new System.Drawing.Point(825, 56);
            this.Btnshowall.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.Btnshowall.Name = "Btnshowall";
            this.Btnshowall.Size = new System.Drawing.Size(75, 29);
            this.Btnshowall.TabIndex = 170;
            this.Btnshowall.Text = "&ShowAll";
            this.Btnshowall.UseVisualStyleBackColor = false;
            this.Btnshowall.Click += new System.EventHandler(this.Btnshowall_Click);
            // 
            // BtnGet1
            // 
            this.BtnGet1.BackColor = System.Drawing.Color.Black;
            this.BtnGet1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet1.ForeColor = System.Drawing.Color.White;
            this.BtnGet1.Location = new System.Drawing.Point(825, 27);
            this.BtnGet1.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnGet1.Name = "BtnGet1";
            this.BtnGet1.Size = new System.Drawing.Size(75, 29);
            this.BtnGet1.TabIndex = 169;
            this.BtnGet1.Text = "&Get";
            this.BtnGet1.UseVisualStyleBackColor = false;
            this.BtnGet1.Click += new System.EventHandler(this.BtnGet1_Click);
            // 
            // txtLocation1
            // 
            this.txtLocation1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtLocation1.Location = new System.Drawing.Point(247, 30);
            this.txtLocation1.Name = "txtLocation1";
            this.txtLocation1.Size = new System.Drawing.Size(154, 21);
            this.txtLocation1.TabIndex = 166;
            this.txtLocation1.Tag = "";
            this.txtLocation1.TextChanged += new System.EventHandler(this.txtLocation1_TextChanged);
            this.txtLocation1.DoubleClick += new System.EventHandler(this.txtLocation1_DoubleClick);
            this.txtLocation1.Enter += new System.EventHandler(this.txtLocation1_Enter);
            this.txtLocation1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtLocation1_KeyDown);
            this.txtLocation1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtLocation1_KeyPress);
            this.txtLocation1.Leave += new System.EventHandler(this.txtLocation1_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(184, 33);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(60, 15);
            this.label7.TabIndex = 167;
            this.label7.Text = "Location :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(406, 34);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(58, 15);
            this.label8.TabIndex = 168;
            this.label8.Text = "Press F1 ";
            this.label8.Visible = false;
            // 
            // txtVendorName1
            // 
            this.txtVendorName1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtVendorName1.Location = new System.Drawing.Point(561, 30);
            this.txtVendorName1.Name = "txtVendorName1";
            this.txtVendorName1.Size = new System.Drawing.Size(231, 21);
            this.txtVendorName1.TabIndex = 164;
            this.txtVendorName1.TextChanged += new System.EventHandler(this.txtVendorName1_TextChanged);
            this.txtVendorName1.DoubleClick += new System.EventHandler(this.txtVendorName1_DoubleClick);
            this.txtVendorName1.Enter += new System.EventHandler(this.txtVendorName1_Enter);
            this.txtVendorName1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtVendorName1_KeyDown);
            this.txtVendorName1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtVendorName1_KeyPress);
            this.txtVendorName1.Leave += new System.EventHandler(this.txtVendorName1_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(466, 33);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(92, 15);
            this.label6.TabIndex = 163;
            this.label6.Text = "Vendor  Name :";
            // 
            // TxtsVendorCode
            // 
            this.TxtsVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsVendorCode.Location = new System.Drawing.Point(561, 30);
            this.TxtsVendorCode.Name = "TxtsVendorCode";
            this.TxtsVendorCode.Size = new System.Drawing.Size(154, 21);
            this.TxtsVendorCode.TabIndex = 432;
            this.TxtsVendorCode.Visible = false;
            // 
            // TxtsLocationCode
            // 
            this.TxtsLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsLocationCode.Location = new System.Drawing.Point(247, 30);
            this.TxtsLocationCode.Name = "TxtsLocationCode";
            this.TxtsLocationCode.Size = new System.Drawing.Size(154, 21);
            this.TxtsLocationCode.TabIndex = 433;
            this.TxtsLocationCode.Tag = "";
            // 
            // FrmGateOutward
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1132, 494);
            this.Controls.Add(this.tabControl1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGateOutward";
            this.Text = "Gate Outward";
            this.Load += new System.EventHandler(this.FrmGateOutward_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmGateOutward_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridRelease)).EndInit();
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditGateOutwars)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnGet;
        private C1.Win.C1FlexGrid.C1FlexGrid GridRelease;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtvendorName;
        private System.Windows.Forms.Label lblhelp;
        private System.Windows.Forms.Label lblhelp1;
        public System.Windows.Forms.TextBox TxtGRNTime;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.TextBox TxtOutwardDate;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblOutwardNo;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtOutwardNo;
        private System.Windows.Forms.Label LblOutwardDate;
        private System.Windows.Forms.Label lblRemarks;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEditGateOutwars;
        private System.Windows.Forms.Button Btnshowall;
        private System.Windows.Forms.Button BtnGet1;
        private System.Windows.Forms.TextBox txtLocation1;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txtVendorName1;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblSCostCenterCode;
        private System.Windows.Forms.TextBox TxtSCostCenterCode;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker Dtp6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtsVendorCode;
        private System.Windows.Forms.TextBox TxtsLocationCode;
        private System.Windows.Forms.TextBox TxtdriverName;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtvehicleNo;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtVendorCode;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label11;
    }
}