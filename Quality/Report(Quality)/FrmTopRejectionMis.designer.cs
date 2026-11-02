namespace SWOT_MFG
{
    partial class FrmTopRejectionMis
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTopRejectionMis));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkRejAll = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.ChkListRejType = new System.Windows.Forms.CheckedListBox();
            this.ChktypeAll = new System.Windows.Forms.CheckBox();
            this.label9 = new System.Windows.Forms.Label();
            this.ChkProductList = new System.Windows.Forms.CheckedListBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.txtFromDate = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.CmbRType = new System.Windows.Forms.ComboBox();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdRejection = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejection)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkRejAll);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.ChkListRejType);
            this.groupBox1.Controls.Add(this.ChktypeAll);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.ChkProductList);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.txtFromDate);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.CmbRType);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.btnHome);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1098, 77);
            this.groupBox1.TabIndex = 464;
            this.groupBox1.TabStop = false;
            // 
            // ChkRejAll
            // 
            this.ChkRejAll.AutoSize = true;
            this.ChkRejAll.Location = new System.Drawing.Point(34, 53);
            this.ChkRejAll.Name = "ChkRejAll";
            this.ChkRejAll.Size = new System.Drawing.Size(37, 17);
            this.ChkRejAll.TabIndex = 6841;
            this.ChkRejAll.Text = "All";
            this.ChkRejAll.UseVisualStyleBackColor = true;
            this.ChkRejAll.CheckedChanged += new System.EventHandler(this.ChkRejAll_CheckedChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(15, 36);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(57, 14);
            this.label4.TabIndex = 6839;
            this.label4.Text = "Rej Type :";
            // 
            // ChkListRejType
            // 
            this.ChkListRejType.FormattingEnabled = true;
            this.ChkListRejType.Items.AddRange(new object[] {
            "Scrap",
            "Rework",
            "Both"});
            this.ChkListRejType.Location = new System.Drawing.Point(75, 39);
            this.ChkListRejType.Name = "ChkListRejType";
            this.ChkListRejType.ScrollAlwaysVisible = true;
            this.ChkListRejType.Size = new System.Drawing.Size(118, 34);
            this.ChkListRejType.TabIndex = 6840;
            // 
            // ChktypeAll
            // 
            this.ChktypeAll.AutoSize = true;
            this.ChktypeAll.Location = new System.Drawing.Point(566, 45);
            this.ChktypeAll.Name = "ChktypeAll";
            this.ChktypeAll.Size = new System.Drawing.Size(37, 17);
            this.ChktypeAll.TabIndex = 6838;
            this.ChktypeAll.Text = "All";
            this.ChktypeAll.UseVisualStyleBackColor = true;
            this.ChktypeAll.CheckedChanged += new System.EventHandler(this.ChktypeAll_CheckedChanged);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(569, 19);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(34, 14);
            this.label9.TabIndex = 6837;
            this.label9.Text = "Type:";
            // 
            // ChkProductList
            // 
            this.ChkProductList.BackColor = System.Drawing.Color.White;
            this.ChkProductList.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.ChkProductList.FormattingEnabled = true;
            this.ChkProductList.Items.AddRange(new object[] {
            "Subcontracter Inspection",
            "Final Inspection",
            "Inprocess Inspection"});
            this.ChkProductList.Location = new System.Drawing.Point(607, 14);
            this.ChkProductList.Name = "ChkProductList";
            this.ChkProductList.Size = new System.Drawing.Size(188, 47);
            this.ChkProductList.TabIndex = 6836;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(529, 15);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 6835;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(350, 14);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 6834;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(443, 15);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(87, 21);
            this.TxtToDate.TabIndex = 6833;
            this.TxtToDate.Visible = false;
            // 
            // txtFromDate
            // 
            this.txtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFromDate.Location = new System.Drawing.Point(261, 14);
            this.txtFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtFromDate.Name = "txtFromDate";
            this.txtFromDate.Size = new System.Drawing.Size(89, 21);
            this.txtFromDate.TabIndex = 6832;
            this.txtFromDate.Visible = false;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(412, 18);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(27, 15);
            this.label13.TabIndex = 6831;
            this.label13.Text = "To :";
            this.label13.Visible = false;
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(217, 16);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(42, 15);
            this.label14.TabIndex = 6830;
            this.label14.Text = "From :";
            this.label14.Visible = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(35, 15);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(37, 13);
            this.label12.TabIndex = 6829;
            this.label12.Text = "Type :";
            // 
            // CmbRType
            // 
            this.CmbRType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRType.FormattingEnabled = true;
            this.CmbRType.Items.AddRange(new object[] {
            "Month Wise",
            "Day Wise"});
            this.CmbRType.Location = new System.Drawing.Point(75, 12);
            this.CmbRType.Name = "CmbRType";
            this.CmbRType.Size = new System.Drawing.Size(121, 21);
            this.CmbRType.TabIndex = 6828;
            this.CmbRType.SelectedIndexChanged += new System.EventHandler(this.CmbRType_SelectedIndexChanged);
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(933, 25);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(68, 25);
            this.Btnrefresh.TabIndex = 500;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.SystemColors.Control;
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.ForeColor = System.Drawing.Color.Black;
            this.btnHome.Location = new System.Drawing.Point(842, 25);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(82, 25);
            this.btnHome.TabIndex = 498;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1011, 25);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(68, 25);
            this.BtnExport.TabIndex = 499;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(443, 42);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 496;
            this.TxtYear.Tag = "N Year";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(401, 44);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 497;
            this.LblYear.Text = "Year :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December"});
            this.CmbMonth.Location = new System.Drawing.Point(261, 40);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(136, 23);
            this.CmbMonth.TabIndex = 494;
            this.CmbMonth.Tag = "S Month";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(216, 46);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(43, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Month :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(565, 164);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(37, 13);
            this.label2.TabIndex = 502;
            this.label2.Text = "Type :";
            this.label2.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Reason",
            "Opeartion",
            "Item"});
            this.CmbType.Location = new System.Drawing.Point(614, 157);
            this.CmbType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(125, 23);
            this.CmbType.TabIndex = 501;
            this.CmbType.Tag = "S Month";
            this.CmbType.Visible = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdRejection);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.CmbType);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 77);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1098, 407);
            this.groupBox2.TabIndex = 465;
            this.groupBox2.TabStop = false;
            // 
            // GrdRejection
            // 
            this.GrdRejection.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdRejection.BackColor = System.Drawing.Color.White;
            this.GrdRejection.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GrdRejection.BackColorFixed = System.Drawing.Color.LightBlue;
            this.GrdRejection.BackColorSel = System.Drawing.Color.Olive;
            this.GrdRejection.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdRejection.Cols = 14;
            this.GrdRejection.ColumnInfo = resources.GetString("GrdRejection.ColumnInfo");
            this.GrdRejection.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdRejection.FixedCols = 0;
            this.GrdRejection.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdRejection.ForeColor = System.Drawing.Color.Black;
            this.GrdRejection.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdRejection.ForeColorSel = System.Drawing.Color.White;
            this.GrdRejection.GridColor = System.Drawing.Color.Silver;
            this.GrdRejection.GridColorFixed = System.Drawing.Color.Black;
            this.GrdRejection.Location = new System.Drawing.Point(3, 16);
            this.GrdRejection.Name = "GrdRejection";
            this.GrdRejection.NodeClosedPicture = null;
            this.GrdRejection.NodeOpenPicture = null;
            this.GrdRejection.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdRejection.OutlineCol = 0;
            this.GrdRejection.Rows = 1;
            this.GrdRejection.Size = new System.Drawing.Size(1092, 388);
            this.GrdRejection.StyleInfo = resources.GetString("GrdRejection.StyleInfo");
            this.GrdRejection.TabIndex = 2;
            this.GrdRejection.Tree.Column = 0;
            this.GrdRejection.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdRejection.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdRejection.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdRejection_KeyDown);
            // 
            // FrmTopRejectionMis
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1098, 484);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTopRejectionMis";
            this.Tag = "Top Rejection";
            this.Text = "Top  Rejection";
            this.Load += new System.EventHandler(this.FrmDailywiseRejection_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRejection)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button btnHome;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdRejection;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox txtFromDate;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.ComboBox CmbRType;
        private System.Windows.Forms.CheckBox ChktypeAll;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.CheckedListBox ChkProductList;
        private System.Windows.Forms.CheckBox ChkRejAll;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckedListBox ChkListRejType;
    }
}