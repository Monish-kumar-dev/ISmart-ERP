namespace SWOT_MFG
{
    partial class FrmUpTimeReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmUpTimeReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.lbltext = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.dtTo = new System.Windows.Forms.DateTimePicker();
            this.dtfrom = new System.Windows.Forms.DateTimePicker();
            this.LblHp = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this._btnPrint = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.txttodt = new System.Windows.Forms.TextBox();
            this.txtfromdt = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.txtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.txtworkingdays = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdMacMainSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdMacMainSch)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.lbltext);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.dtTo);
            this.groupBox1.Controls.Add(this.dtfrom);
            this.groupBox1.Controls.Add(this.LblHp);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this._btnPrint);
            this.groupBox1.Controls.Add(this.btnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.txttodt);
            this.groupBox1.Controls.Add(this.txtfromdt);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.txtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1010, 86);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // lbltext
            // 
            this.lbltext.AutoSize = true;
            this.lbltext.Font = new System.Drawing.Font("Microsoft Sans Serif", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbltext.ForeColor = System.Drawing.Color.Maroon;
            this.lbltext.Location = new System.Drawing.Point(236, 97);
            this.lbltext.Name = "lbltext";
            this.lbltext.Size = new System.Drawing.Size(16, 24);
            this.lbltext.TabIndex = 6702;
            this.lbltext.Text = ".";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(470, 223);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 6701;
            this.label5.Text = "Item Code :";
            // 
            // dtTo
            // 
            this.dtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.dtTo.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dtTo.Location = new System.Drawing.Point(701, 42);
            this.dtTo.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.dtTo.Name = "dtTo";
            this.dtTo.Size = new System.Drawing.Size(19, 21);
            this.dtTo.TabIndex = 6692;
            this.dtTo.TabStop = false;
            this.dtTo.ValueChanged += new System.EventHandler(this.dtTo_ValueChanged);
            this.dtTo.Validated += new System.EventHandler(this.dtTo_Validated);
            // 
            // dtfrom
            // 
            this.dtfrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.dtfrom.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dtfrom.Location = new System.Drawing.Point(537, 42);
            this.dtfrom.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.dtfrom.Name = "dtfrom";
            this.dtfrom.Size = new System.Drawing.Size(20, 21);
            this.dtfrom.TabIndex = 6690;
            this.dtfrom.TabStop = false;
            this.dtfrom.ValueChanged += new System.EventHandler(this.dtfrom_ValueChanged);
            this.dtfrom.Validated += new System.EventHandler(this.dtfrom_Validated);
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(522, 21);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(58, 15);
            this.LblHp.TabIndex = 6698;
            this.LblHp.Text = "Press F1 ";
            this.LblHp.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(53, 22);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(92, 15);
            this.label4.TabIndex = 6700;
            this.label4.Text = "Location Code :";
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtLocName.Location = new System.Drawing.Point(241, 18);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(279, 21);
            this.TxtLocName.TabIndex = 6697;
            this.TxtLocName.TabStop = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(761, 19);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(100, 25);
            this.BtnExcelExport.TabIndex = 6699;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(148, 18);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.Size = new System.Drawing.Size(94, 21);
            this.TxtLocCode.TabIndex = 6696;
            this.TxtLocCode.Tag = "S Location";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(865, 18);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 6698;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(865, 48);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(80, 25);
            this.btnRefresh.TabIndex = 6696;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(761, 48);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 25);
            this.BtnProcess.TabIndex = 6697;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // txttodt
            // 
            this.txttodt.AcceptsReturn = true;
            this.txttodt.BackColor = System.Drawing.SystemColors.Window;
            this.txttodt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txttodt.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txttodt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txttodt.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txttodt.Location = new System.Drawing.Point(622, 42);
            this.txttodt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txttodt.MaxLength = 75;
            this.txttodt.Name = "txttodt";
            this.txttodt.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txttodt.Size = new System.Drawing.Size(99, 20);
            this.txttodt.TabIndex = 6691;
            this.txttodt.Tag = "";
            this.txttodt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txttodt_KeyPress);
            this.txttodt.Leave += new System.EventHandler(this.txttodt_Leave);
            // 
            // txtfromdt
            // 
            this.txtfromdt.BackColor = System.Drawing.Color.White;
            this.txtfromdt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfromdt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfromdt.Location = new System.Drawing.Point(448, 42);
            this.txtfromdt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtfromdt.Name = "txtfromdt";
            this.txtfromdt.Size = new System.Drawing.Size(99, 20);
            this.txtfromdt.TabIndex = 6689;
            this.txtfromdt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtfromdt_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(569, 45);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 6688;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(380, 45);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 6687;
            this.label1.Text = "From Date :";
            // 
            // txtItemName
            // 
            this.txtItemName.BackColor = System.Drawing.SystemColors.ScrollBar;
            this.txtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.txtItemName.Location = new System.Drawing.Point(239, 42);
            this.txtItemName.Name = "txtItemName";
            this.txtItemName.ReadOnly = true;
            this.txtItemName.Size = new System.Drawing.Size(94, 21);
            this.txtItemName.TabIndex = 6686;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(148, 42);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(94, 21);
            this.TxtItemCode.TabIndex = 6683;
            this.TxtItemCode.Tag = "S Maintenance Category";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(76, 47);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(69, 15);
            this.label11.TabIndex = 6684;
            this.label11.Text = "Item Code :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(1014, 31);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(88, 15);
            this.label3.TabIndex = 6694;
            this.label3.Text = "Working Days :";
            this.label3.Visible = false;
            // 
            // txtworkingdays
            // 
            this.txtworkingdays.BackColor = System.Drawing.Color.White;
            this.txtworkingdays.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtworkingdays.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtworkingdays.Location = new System.Drawing.Point(1017, 61);
            this.txtworkingdays.Name = "txtworkingdays";
            this.txtworkingdays.ReadOnly = true;
            this.txtworkingdays.Size = new System.Drawing.Size(94, 21);
            this.txtworkingdays.TabIndex = 6693;
            this.txtworkingdays.Tag = "S Maintenance Category";
            this.txtworkingdays.Visible = false;
            this.txtworkingdays.TextChanged += new System.EventHandler(this.txtworkingdays_TextChanged);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(1037, 134);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 31);
            this.button1.TabIndex = 6695;
            this.button1.Text = "&count";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Visible = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxGrdMacMainSch);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 86);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1010, 378);
            this.groupBox2.TabIndex = 6686;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdMacMainSch
            // 
            this.FlxGrdMacMainSch.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxGrdMacMainSch.AllowFiltering = true;
            this.FlxGrdMacMainSch.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.FlxGrdMacMainSch.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.FlxGrdMacMainSch.AutoResize = true;
            this.FlxGrdMacMainSch.BackColor = System.Drawing.Color.White;
            this.FlxGrdMacMainSch.ColumnInfo = resources.GetString("FlxGrdMacMainSch.ColumnInfo");
            this.FlxGrdMacMainSch.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdMacMainSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxGrdMacMainSch.ForeColor = System.Drawing.Color.Black;
            this.FlxGrdMacMainSch.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdMacMainSch.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdMacMainSch.MinimumSize = new System.Drawing.Size(627, 62);
            this.FlxGrdMacMainSch.Name = "FlxGrdMacMainSch";
            this.FlxGrdMacMainSch.Rows.Count = 2;
            this.FlxGrdMacMainSch.Rows.DefaultSize = 19;
            this.FlxGrdMacMainSch.Rows.Fixed = 2;
            this.FlxGrdMacMainSch.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlxGrdMacMainSch.Size = new System.Drawing.Size(1004, 359);
            this.FlxGrdMacMainSch.StyleInfo = resources.GetString("FlxGrdMacMainSch.StyleInfo");
            this.FlxGrdMacMainSch.TabIndex = 461;
            this.FlxGrdMacMainSch.TabStop = false;
            // 
            // FrmUpTimeReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1010, 464);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.txtworkingdays);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmUpTimeReport";
            this.Text = "Up Time";
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdMacMainSch)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtfromdt;
        private System.Windows.Forms.DateTimePicker dtfrom;
        public System.Windows.Forms.TextBox txttodt;
        private System.Windows.Forms.DateTimePicker dtTo;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtworkingdays;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtLocCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdMacMainSch;
        public System.Windows.Forms.TextBox txtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label lbltext;
        private System.Windows.Forms.Label label5;

    }
}