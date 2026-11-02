namespace SWOT_MFG
{
    partial class FrmWagesRegister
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmWagesRegister));
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.c1FlexGrid1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.c1FlexGrid1.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.c1FlexGrid1.Location = new System.Drawing.Point(12, 53);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 1;
            this.c1FlexGrid1.Rows.DefaultSize = 19;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1168, 430);
            this.c1FlexGrid1.TabIndex = 0;
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Location = new System.Drawing.Point(986, 9);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(93, 29);
            this.BtnPrint.TabIndex = 479;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(884, 8);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 30);
            this.BtnExport.TabIndex = 478;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(736, 13);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 21);
            this.CmbPrint.TabIndex = 477;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(458, 11);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 30);
            this.btnRefresh.TabIndex = 476;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(356, 11);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 30);
            this.BtnProcess.TabIndex = 475;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(22, 19);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 482;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(224, 16);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 481;
            this.TxtYear.Tag = "N Year";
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
            "NOV ",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(76, 15);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(76, 23);
            this.CmbMonth.TabIndex = 480;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(181, 19);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 483;
            this.LblYear.Text = "Year :";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(330, 17);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 485;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(157, 17);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 484;
            this.LblS3.Text = "*";
            // 
            // FrmWagesRegister
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1252, 488);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.LblS4);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.c1FlexGrid1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmWagesRegister";
            this.Text = "Wages Register";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmWagesRegister_FormClosing);
            this.Load += new System.EventHandler(this.FrmWagesRegister_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
    }
}