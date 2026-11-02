namespace SWOT_MFG
{
    partial class frmTDSRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmTDSRpt));
            this.GrdPayMode = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.CmbProcessType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayMode)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdPayMode
            // 
            this.GrdPayMode.AllowFiltering = true;
            this.GrdPayMode.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdPayMode.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdPayMode.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.GrdPayMode.BackColorBkg = System.Drawing.Color.Lavender;
            this.GrdPayMode.BackColorFixed = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.GrdPayMode.BackColorSel = System.Drawing.Color.Teal;
            this.GrdPayMode.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPayMode.ColumnInfo = resources.GetString("GrdPayMode.ColumnInfo");
            this.GrdPayMode.FixedCols = 0;
            this.GrdPayMode.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPayMode.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdPayMode.ForeColorFixed = System.Drawing.Color.White;
            this.GrdPayMode.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.GrdPayMode.GridColor = System.Drawing.Color.RoyalBlue;
            this.GrdPayMode.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPayMode.Location = new System.Drawing.Point(4, 50);
            this.GrdPayMode.Name = "GrdPayMode";
            this.GrdPayMode.NodeClosedPicture = null;
            this.GrdPayMode.NodeOpenPicture = null;
            this.GrdPayMode.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdPayMode.OutlineCol = 0;
            this.GrdPayMode.Rows = 1;
            this.GrdPayMode.Size = new System.Drawing.Size(1107, 403);
            this.GrdPayMode.StyleInfo = resources.GetString("GrdPayMode.StyleInfo");
            this.GrdPayMode.TabIndex = 456;
            this.GrdPayMode.Tree.Column = 0;
            this.GrdPayMode.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdPayMode.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // btnRefresh
            // 
            this.btnRefresh.BackColor = System.Drawing.Color.LimeGreen;
            this.btnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnRefresh.ForeColor = System.Drawing.Color.White;
            this.btnRefresh.Location = new System.Drawing.Point(972, 13);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(85, 31);
            this.btnRefresh.TabIndex = 458;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.UseVisualStyleBackColor = false;
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.LimeGreen;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(900, 13);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(68, 31);
            this.BtnProcess.TabIndex = 457;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // CmbProcessType
            // 
            this.CmbProcessType.FormattingEnabled = true;
            this.CmbProcessType.Items.AddRange(new object[] {
            "CANTEEN",
            "EXTRA WORKING HOURS",
            "N.S.ALLOWANCE",
            "OTHER DEDUT",
            "TDS",
            "VARIABLE PAY 10%"});
            this.CmbProcessType.Location = new System.Drawing.Point(114, 17);
            this.CmbProcessType.Name = "CmbProcessType";
            this.CmbProcessType.Size = new System.Drawing.Size(144, 21);
            this.CmbProcessType.TabIndex = 479;
            this.CmbProcessType.Tag = "S Process Type";
            this.CmbProcessType.SelectedIndexChanged += new System.EventHandler(this.CmbProcessType_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Purple;
            this.label1.Location = new System.Drawing.Point(12, 19);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(100, 15);
            this.label1.TabIndex = 478;
            this.label1.Text = "Process Type :";
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1063, 13);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(45, 31);
            this.BtnExcelExport.TabIndex = 459;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.label2.ForeColor = System.Drawing.Color.Purple;
            this.label2.Location = new System.Drawing.Point(264, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(115, 15);
            this.label2.TabIndex = 480;
            this.label2.Text = "Employee Code :";
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Enabled = false;
            this.TxtEmpName.Location = new System.Drawing.Point(461, 16);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(127, 20);
            this.TxtEmpName.TabIndex = 481;
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(388, 16);
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(73, 20);
            this.TxtEmpCode.TabIndex = 482;
            this.TxtEmpCode.Tag = "S Location Code";
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick);
            this.TxtEmpCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpCode_KeyDown);
            this.TxtEmpCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpCode_KeyPress);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(595, 17);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 485;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(803, 16);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(71, 21);
            this.TxtYear.TabIndex = 484;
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
            this.CmbMonth.Location = new System.Drawing.Point(649, 13);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(86, 23);
            this.CmbMonth.TabIndex = 483;
            this.CmbMonth.Tag = "S Month";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(759, 18);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 486;
            this.LblYear.Text = "Year :";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(741, 17);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 487;
            this.LblS3.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(879, 17);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(15, 18);
            this.label3.TabIndex = 488;
            this.label3.Text = "*";
            // 
            // frmTDSRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1113, 457);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtEmpName);
            this.Controls.Add(this.TxtEmpCode);
            this.Controls.Add(this.CmbProcessType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.GrdPayMode);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmTDSRpt";
            this.Text = "TDS REPORT";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.frmPayMode_FormClosing);
            this.Load += new System.EventHandler(this.frmPayMode_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.frmPayMode_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayMode)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPayMode;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.ComboBox CmbProcessType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtEmpCode;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label label3;
    }
}