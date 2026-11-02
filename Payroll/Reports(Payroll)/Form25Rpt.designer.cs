namespace SWOT_MFG
{
    partial class Form25Rpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form25Rpt));
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.LblEmpl = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Location = new System.Drawing.Point(6, 46);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 2;
            this.c1FlexGrid1.Rows.DefaultSize = 19;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1346, 419);
            this.c1FlexGrid1.TabIndex = 0;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1069, 8);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 29);
            this.button1.TabIndex = 474;
            this.button1.Text = "&Print";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(967, 7);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 30);
            this.BtnExport.TabIndex = 473;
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
            this.CmbPrint.Location = new System.Drawing.Point(819, 12);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 21);
            this.CmbPrint.TabIndex = 472;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(553, 8);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 30);
            this.btnRefresh.TabIndex = 471;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(51, 16);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 467;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(310, 11);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 465;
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
            this.CmbMonth.Location = new System.Drawing.Point(105, 12);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(99, 23);
            this.CmbMonth.TabIndex = 464;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(451, 8);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 30);
            this.BtnProcess.TabIndex = 466;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(267, 14);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 468;
            this.LblYear.Text = "Year :";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(416, 15);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 470;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(210, 17);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 469;
            this.LblS3.Text = "*";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(204, 46);
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(244, 21);
            this.TxtEmployeeName.TabIndex = 477;
            this.TxtEmployeeName.Visible = false;
            this.TxtEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeName_KeyDown);
            this.TxtEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeName_KeyPress);
            // 
            // LblEmpl
            // 
            this.LblEmpl.AutoSize = true;
            this.LblEmpl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmpl.Location = new System.Drawing.Point(2, 49);
            this.LblEmpl.Name = "LblEmpl";
            this.LblEmpl.Size = new System.Drawing.Size(100, 15);
            this.LblEmpl.TabIndex = 476;
            this.LblEmpl.Text = "Employee Code :";
            this.LblEmpl.Visible = false;
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(104, 46);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(100, 21);
            this.TxtEmployeeCode.TabIndex = 475;
            this.TxtEmployeeCode.Visible = false;
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            // 
            // Form25Rpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1370, 474);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.TxtEmployeeName);
            this.Controls.Add(this.LblEmpl);
            this.Controls.Add(this.TxtEmployeeCode);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.LblS4);
            this.Controls.Add(this.LblS3);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "Form25Rpt";
            this.Text = "Muster Roll and Register Of Compensatory Holidays";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Form25Rpt_FormClosing);
            this.Load += new System.EventHandler(this.Form25Rpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private System.Windows.Forms.Label LblEmpl;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
    }
}