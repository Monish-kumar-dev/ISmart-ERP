namespace SWOT_MFG
{
    partial class FrmPriceTrendingMIS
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPriceTrendingMIS));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkallSubGroup = new System.Windows.Forms.CheckBox();
            this.label1 = new System.Windows.Forms.Label();
            this.ChklistSubgroup = new System.Windows.Forms.CheckedListBox();
            this.ChkMainGroupAll = new System.Windows.Forms.CheckBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.LblMand = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblYear = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.c1FlexGridClassic1 = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkallSubGroup);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.ChklistSubgroup);
            this.groupBox1.Controls.Add(this.ChkMainGroupAll);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.ChkListMainGroup);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.LblMand);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.LblS4);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1278, 125);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // ChkallSubGroup
            // 
            this.ChkallSubGroup.AutoSize = true;
            this.ChkallSubGroup.Location = new System.Drawing.Point(592, 43);
            this.ChkallSubGroup.Name = "ChkallSubGroup";
            this.ChkallSubGroup.Size = new System.Drawing.Size(37, 17);
            this.ChkallSubGroup.TabIndex = 6814;
            this.ChkallSubGroup.Text = "All";
            this.ChkallSubGroup.UseVisualStyleBackColor = true;
            this.ChkallSubGroup.CheckedChanged += new System.EventHandler(this.ChkallSubGroup_CheckedChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(578, 15);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(69, 14);
            this.label1.TabIndex = 6812;
            this.label1.Text = "Sub Group :";
            // 
            // ChklistSubgroup
            // 
            this.ChklistSubgroup.FormattingEnabled = true;
            this.ChklistSubgroup.Location = new System.Drawing.Point(654, 15);
            this.ChklistSubgroup.Name = "ChklistSubgroup";
            this.ChklistSubgroup.ScrollAlwaysVisible = true;
            this.ChklistSubgroup.Size = new System.Drawing.Size(172, 64);
            this.ChklistSubgroup.TabIndex = 6813;
            // 
            // ChkMainGroupAll
            // 
            this.ChkMainGroupAll.AutoSize = true;
            this.ChkMainGroupAll.Location = new System.Drawing.Point(350, 43);
            this.ChkMainGroupAll.Name = "ChkMainGroupAll";
            this.ChkMainGroupAll.Size = new System.Drawing.Size(37, 17);
            this.ChkMainGroupAll.TabIndex = 6811;
            this.ChkMainGroupAll.Text = "All";
            this.ChkMainGroupAll.UseVisualStyleBackColor = true;
            this.ChkMainGroupAll.CheckedChanged += new System.EventHandler(this.ChkMainGroupAll_CheckedChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(310, 17);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(77, 14);
            this.LblEntryNo.TabIndex = 6809;
            this.LblEntryNo.Text = "Main Group :";
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(394, 15);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.ScrollAlwaysVisible = true;
            this.ChkListMainGroup.Size = new System.Drawing.Size(172, 64);
            this.ChkListMainGroup.TabIndex = 6810;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1054, 39);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 25);
            this.BtnExcelExport.TabIndex = 6714;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Location = new System.Drawing.Point(884, 38);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(82, 25);
            this.BtnProcess.TabIndex = 6711;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(972, 38);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(76, 25);
            this.Btnrefresh.TabIndex = 6712;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1092, 38);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 6713;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // LblMand
            // 
            this.LblMand.AutoSize = true;
            this.LblMand.BackColor = System.Drawing.Color.Transparent;
            this.LblMand.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblMand.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMand.ForeColor = System.Drawing.Color.Blue;
            this.LblMand.Location = new System.Drawing.Point(1032, 101);
            this.LblMand.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMand.Size = new System.Drawing.Size(109, 15);
            this.LblMand.TabIndex = 6710;
            this.LblMand.Text = "* Mandatory Fields";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(107, 18);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 43;
            this.TxtYear.Tag = "N Year";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(213, 21);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 45;
            this.LblS4.Text = "*";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(62, 19);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 44;
            this.LblYear.Text = "Year :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.c1FlexGridClassic1);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 125);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1278, 343);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // c1FlexGridClassic1
            // 
            this.c1FlexGridClassic1.BackColorFixed = System.Drawing.Color.Moccasin;
            this.c1FlexGridClassic1.Cols = 0;
            this.c1FlexGridClassic1.ColumnInfo = "0,0,0,0,0,95,Columns:";
            this.c1FlexGridClassic1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.c1FlexGridClassic1.FixedCols = 0;
            this.c1FlexGridClassic1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.c1FlexGridClassic1.ForeColorFixed = System.Drawing.Color.Black;
            this.c1FlexGridClassic1.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.c1FlexGridClassic1.Location = new System.Drawing.Point(3, 16);
            this.c1FlexGridClassic1.Name = "c1FlexGridClassic1";
            this.c1FlexGridClassic1.NodeClosedPicture = null;
            this.c1FlexGridClassic1.NodeOpenPicture = null;
            this.c1FlexGridClassic1.OutlineCol = -1;
            this.c1FlexGridClassic1.Size = new System.Drawing.Size(1272, 324);
            this.c1FlexGridClassic1.StyleInfo = resources.GetString("c1FlexGridClassic1.StyleInfo");
            this.c1FlexGridClassic1.TabIndex = 0;
            this.c1FlexGridClassic1.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmPriceTrendingMIS
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1278, 468);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPriceTrendingMIS";
            this.Tag = "Price Trending";
            this.Text = "Price Trending";
            this.Load += new System.EventHandler(this.FrmPriceTrendingMIS_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic c1FlexGridClassic1;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.CheckBox ChkallSubGroup;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.CheckedListBox ChklistSubgroup;
        private System.Windows.Forms.CheckBox ChkMainGroupAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
    }
}