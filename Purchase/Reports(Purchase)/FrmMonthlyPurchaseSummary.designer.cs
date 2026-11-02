namespace SWOT_MFG
{
    partial class FrmMonthlyPurchaseSummary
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMonthlyPurchaseSummary));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.LblMand = new System.Windows.Forms.Label();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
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
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.Btnrefresh);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.LblMand);
            this.groupBox1.Controls.Add(this.LblMonth);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.LblS3);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.LblS4);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1003, 70);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(742, 27);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 25);
            this.BtnExcelExport.TabIndex = 6709;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Location = new System.Drawing.Point(572, 26);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(82, 25);
            this.BtnProcess.TabIndex = 6706;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(660, 26);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(76, 25);
            this.Btnrefresh.TabIndex = 6707;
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
            this.BtnPrint.Location = new System.Drawing.Point(780, 26);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 6708;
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
            this.LblMand.Location = new System.Drawing.Point(882, 46);
            this.LblMand.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.LblMand.Name = "LblMand";
            this.LblMand.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblMand.Size = new System.Drawing.Size(109, 15);
            this.LblMand.TabIndex = 6705;
            this.LblMand.Text = "* Mandatory Fields";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(65, 28);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 39;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(325, 28);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 38;
            this.TxtYear.Tag = "N Year";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(249, 30);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 41;
            this.LblS3.Text = "*";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(119, 26);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 37;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(431, 30);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 42;
            this.LblS4.Text = "*";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(281, 29);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 40;
            this.LblYear.Text = "Year :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.c1FlexGridClassic1);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 70);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1003, 442);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // c1FlexGridClassic1
            // 
            this.c1FlexGridClassic1.BackColorFixed = System.Drawing.Color.MediumSlateBlue;
            this.c1FlexGridClassic1.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.c1FlexGridClassic1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.c1FlexGridClassic1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.c1FlexGridClassic1.ForeColorFixed = System.Drawing.Color.White;
            this.c1FlexGridClassic1.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.c1FlexGridClassic1.Location = new System.Drawing.Point(3, 16);
            this.c1FlexGridClassic1.Name = "c1FlexGridClassic1";
            this.c1FlexGridClassic1.NodeClosedPicture = null;
            this.c1FlexGridClassic1.NodeOpenPicture = null;
            this.c1FlexGridClassic1.OutlineCol = -1;
            this.c1FlexGridClassic1.Size = new System.Drawing.Size(997, 423);
            this.c1FlexGridClassic1.StyleInfo = resources.GetString("c1FlexGridClassic1.StyleInfo");
            this.c1FlexGridClassic1.TabIndex = 0;
            this.c1FlexGridClassic1.TreeColor = System.Drawing.Color.DarkGray;
            this.c1FlexGridClassic1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGridClassic1_KeyDown);
            // 
            // FrmMonthlyPurchaseSummary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1003, 512);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMonthlyPurchaseSummary";
            this.Tag = "Monthly Purchase Summary";
            this.Text = "Monthly Purchase Summary";
            this.Load += new System.EventHandler(this.FrmMonthlyPurchaseSummary_Load);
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
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.Label LblMand;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblYear;
    }
}