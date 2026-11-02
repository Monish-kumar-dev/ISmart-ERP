namespace SWOT_MFG
{
    partial class FrmSalesMRP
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSalesMRP));
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label9 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtScheduleMonth = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtPartCode = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblItem = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.txtPartName = new System.Windows.Forms.TextBox();
            this.txtcust = new System.Windows.Forms.TextBox();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.label9);
            this.groupBox2.Controls.Add(this.CmbType);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.label7);
            this.groupBox2.Controls.Add(this.TxtScheduleMonth);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.TxtPartCode);
            this.groupBox2.Controls.Add(this.label8);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.button2);
            this.groupBox2.Controls.Add(this.button1);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Controls.Add(this.LblFrom);
            this.groupBox2.Controls.Add(this.TxtLocationName);
            this.groupBox2.Controls.Add(this.LblTo);
            this.groupBox2.Controls.Add(this.TxtLocationCode);
            this.groupBox2.Controls.Add(this.DTP6);
            this.groupBox2.Controls.Add(this.label24);
            this.groupBox2.Controls.Add(this.TxtTo);
            this.groupBox2.Controls.Add(this.DTP5);
            this.groupBox2.Controls.Add(this.Lblhp1);
            this.groupBox2.Controls.Add(this.LblItem);
            this.groupBox2.Controls.Add(this.TxtFrom);
            this.groupBox2.Controls.Add(this.TxtCustCode);
            this.groupBox2.Controls.Add(this.txtPartName);
            this.groupBox2.Controls.Add(this.txtcust);
            this.groupBox2.Location = new System.Drawing.Point(3, -2);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1124, 92);
            this.groupBox2.TabIndex = 442;
            this.groupBox2.TabStop = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(494, 16);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(39, 15);
            this.label9.TabIndex = 6787;
            this.label9.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Summary"});
            this.CmbType.Location = new System.Drawing.Point(536, 14);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(132, 21);
            this.CmbType.TabIndex = 6786;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            this.CmbType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbType_KeyDown);
            this.CmbType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbType_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(676, 42);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(105, 15);
            this.label6.TabIndex = 6783;
            this.label6.Text = "Press F1 For Help";
            this.label6.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(461, 42);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(69, 15);
            this.label7.TabIndex = 6782;
            this.label7.Text = "Bussiness :";
            // 
            // TxtScheduleMonth
            // 
            this.TxtScheduleMonth.BackColor = System.Drawing.Color.White;
            this.TxtScheduleMonth.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtScheduleMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtScheduleMonth.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtScheduleMonth.Location = new System.Drawing.Point(536, 40);
            this.TxtScheduleMonth.Name = "TxtScheduleMonth";
            this.TxtScheduleMonth.ReadOnly = true;
            this.TxtScheduleMonth.Size = new System.Drawing.Size(134, 21);
            this.TxtScheduleMonth.TabIndex = 6781;
            this.TxtScheduleMonth.Tag = "";
            this.TxtScheduleMonth.DoubleClick += new System.EventHandler(this.TxtScheduleMonth_DoubleClick);
            this.TxtScheduleMonth.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtScheduleMonth_KeyDown);
            this.TxtScheduleMonth.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtScheduleMonth_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(49, 66);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(67, 15);
            this.label4.TabIndex = 6779;
            this.label4.Text = "Part Code :";
            // 
            // TxtPartCode
            // 
            this.TxtPartCode.BackColor = System.Drawing.Color.White;
            this.TxtPartCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartCode.Location = new System.Drawing.Point(124, 64);
            this.TxtPartCode.Name = "TxtPartCode";
            this.TxtPartCode.ReadOnly = true;
            this.TxtPartCode.Size = new System.Drawing.Size(184, 21);
            this.TxtPartCode.TabIndex = 6778;
            this.TxtPartCode.Tag = "";
            this.TxtPartCode.DoubleClick += new System.EventHandler(this.TxtPartCode_DoubleClick);
            this.TxtPartCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCode_KeyDown);
            this.TxtPartCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCode_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(311, 17);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(13, 15);
            this.label8.TabIndex = 6777;
            this.label8.Text = "*";
            this.label8.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(320, 66);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(105, 15);
            this.label3.TabIndex = 452;
            this.label3.Text = "Press F1 For Help";
            this.label3.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(321, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(105, 15);
            this.label2.TabIndex = 451;
            this.label2.Text = "Press F1 For Help";
            this.label2.Visible = false;
            // 
            // button2
            // 
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(1016, 28);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(90, 27);
            this.button2.TabIndex = 450;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button1.Location = new System.Drawing.Point(920, 29);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 27);
            this.button1.TabIndex = 449;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Image = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.Image")));
            this.BtnSubmit.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnSubmit.Location = new System.Drawing.Point(819, 29);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 27);
            this.BtnSubmit.TabIndex = 446;
            this.BtnSubmit.Text = "&Process";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(832, 94);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 429;
            this.LblFrom.Text = "From :";
            this.LblFrom.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(124, 14);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 443;
            this.TxtLocationName.Tag = "";
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(980, 93);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 433;
            this.LblTo.Text = "To :";
            this.LblTo.Visible = false;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(124, 14);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 441;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(1078, 91);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 435;
            this.DTP6.Visible = false;
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(56, 16);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(60, 15);
            this.label24.TabIndex = 442;
            this.label24.Text = "Location :";
            // 
            // TxtTo
            // 
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(1009, 91);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 434;
            this.TxtTo.Visible = false;
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.DTP5.Location = new System.Drawing.Point(950, 92);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 20);
            this.DTP5.TabIndex = 431;
            this.DTP5.Visible = false;
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(320, 41);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(18, 39);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(98, 15);
            this.LblItem.TabIndex = 28;
            this.LblItem.Text = "Customer Code :";
            // 
            // TxtFrom
            // 
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(878, 92);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 430;
            this.TxtFrom.Visible = false;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.Location = new System.Drawing.Point(124, 38);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.Size = new System.Drawing.Size(184, 21);
            this.TxtCustCode.TabIndex = 10;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtScheduleNo_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtScheduleNo_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtScheduleNo_KeyPress);
            // 
            // txtPartName
            // 
            this.txtPartName.BackColor = System.Drawing.Color.White;
            this.txtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPartName.Location = new System.Drawing.Point(190, 64);
            this.txtPartName.Name = "txtPartName";
            this.txtPartName.ReadOnly = true;
            this.txtPartName.Size = new System.Drawing.Size(102, 21);
            this.txtPartName.TabIndex = 6784;
            this.txtPartName.Tag = "";
            this.txtPartName.Visible = false;
            // 
            // txtcust
            // 
            this.txtcust.BackColor = System.Drawing.Color.White;
            this.txtcust.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtcust.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtcust.Location = new System.Drawing.Point(224, 38);
            this.txtcust.Name = "txtcust";
            this.txtcust.ReadOnly = true;
            this.txtcust.Size = new System.Drawing.Size(82, 21);
            this.txtcust.TabIndex = 6785;
            this.txtcust.Tag = "";
            this.txtcust.Visible = false;
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(4, 96);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.Size = new System.Drawing.Size(1111, 386);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 443;
            this.GrdSummary.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSummary_KeyDown);
            // 
            // FrmSalesMRP
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1127, 489);
            this.Controls.Add(this.GrdSummary);
            this.Controls.Add(this.groupBox2);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSalesMRP";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Business Wise Sales ";
            this.Load += new System.EventHandler(this.FrmScheduleSummary_Load);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblFrom;
        public System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblTo;
        public System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.DateTimePicker DTP6;
        public System.Windows.Forms.Label label24;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtPartCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtScheduleMonth;
        private System.Windows.Forms.TextBox txtPartName;
        private System.Windows.Forms.TextBox txtcust;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.ComboBox CmbType;

    }
}