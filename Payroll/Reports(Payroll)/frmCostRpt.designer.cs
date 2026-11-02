namespace SWOT_MFG
{
    partial class FrmSalaryComparisionReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSalaryComparisionReport));
            this.GrdPayMode = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.LblMonth = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.c1FlexGridClassic1 = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.TxtEmpCode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayMode)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).BeginInit();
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
            this.GrdPayMode.Size = new System.Drawing.Size(987, 403);
            this.GrdPayMode.StyleInfo = resources.GetString("GrdPayMode.StyleInfo");
            this.GrdPayMode.TabIndex = 456;
            this.GrdPayMode.Tree.Column = 0;
            this.GrdPayMode.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdPayMode.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdPayMode.Click += new System.EventHandler(this.GrdPayMode_Click);
            this.GrdPayMode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPayMode_KeyDown);
            // 
            // btnRefresh
            // 
            this.btnRefresh.BackColor = System.Drawing.Color.LimeGreen;
            this.btnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnRefresh.ForeColor = System.Drawing.Color.White;
            this.btnRefresh.Location = new System.Drawing.Point(912, 9);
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
            this.BtnProcess.Location = new System.Drawing.Point(823, 9);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(85, 31);
            this.BtnProcess.TabIndex = 457;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1004, 9);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(45, 31);
            this.BtnExcelExport.TabIndex = 459;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(17, 13);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 461;
            this.LblMonth.Text = "Month :";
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
            this.CmbMonth.Location = new System.Drawing.Point(69, 9);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 460;
            this.CmbMonth.Tag = "";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(201, 11);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 462;
            this.LblS3.Text = "*";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(256, 12);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 463;
            this.TxtYear.Tag = "";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(215, 15);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 464;
            this.LblYear.Text = "Year :";
            // 
            // c1FlexGridClassic1
            // 
            this.c1FlexGridClassic1.AllowFiltering = true;
            this.c1FlexGridClassic1.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.c1FlexGridClassic1.BackColor = System.Drawing.Color.GhostWhite;
            this.c1FlexGridClassic1.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.c1FlexGridClassic1.BackColorBkg = System.Drawing.Color.Lavender;
            this.c1FlexGridClassic1.BackColorFixed = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.c1FlexGridClassic1.BackColorSel = System.Drawing.Color.Teal;
            this.c1FlexGridClassic1.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.c1FlexGridClassic1.ColumnInfo = resources.GetString("c1FlexGridClassic1.ColumnInfo");
            this.c1FlexGridClassic1.FixedCols = 0;
            this.c1FlexGridClassic1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.c1FlexGridClassic1.ForeColor = System.Drawing.Color.MidnightBlue;
            this.c1FlexGridClassic1.ForeColorFixed = System.Drawing.Color.White;
            this.c1FlexGridClassic1.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.c1FlexGridClassic1.GridColor = System.Drawing.Color.RoyalBlue;
            this.c1FlexGridClassic1.GridColorFixed = System.Drawing.Color.Black;
            this.c1FlexGridClassic1.Location = new System.Drawing.Point(4, 50);
            this.c1FlexGridClassic1.Name = "c1FlexGridClassic1";
            this.c1FlexGridClassic1.NodeClosedPicture = null;
            this.c1FlexGridClassic1.NodeOpenPicture = null;
            this.c1FlexGridClassic1.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.c1FlexGridClassic1.OutlineCol = 0;
            this.c1FlexGridClassic1.Rows = 1;
            this.c1FlexGridClassic1.Size = new System.Drawing.Size(1045, 403);
            this.c1FlexGridClassic1.StyleInfo = resources.GetString("c1FlexGridClassic1.StyleInfo");
            this.c1FlexGridClassic1.TabIndex = 465;
            this.c1FlexGridClassic1.Tree.Column = 0;
            this.c1FlexGridClassic1.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.c1FlexGridClassic1.TreeColor = System.Drawing.Color.DarkGray;
            this.c1FlexGridClassic1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGridClassic1_KeyDown);
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Location = new System.Drawing.Point(737, 17);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(80, 17);
            this.checkBox1.TabIndex = 466;
            this.checkBox1.Text = "checkBox1";
            this.checkBox1.UseVisualStyleBackColor = true;
            this.checkBox1.Visible = false;
            this.checkBox1.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold);
            this.label2.ForeColor = System.Drawing.Color.Purple;
            this.label2.Location = new System.Drawing.Point(367, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(115, 15);
            this.label2.TabIndex = 483;
            this.label2.Text = "Employee Code :";
            this.label2.Visible = false;
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Enabled = false;
            this.TxtEmpName.Location = new System.Drawing.Point(566, 17);
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(165, 20);
            this.TxtEmpName.TabIndex = 484;
            this.TxtEmpName.Visible = false;
            // 
            // TxtEmpCode
            // 
            this.TxtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpCode.Location = new System.Drawing.Point(493, 17);
            this.TxtEmpCode.Name = "TxtEmpCode";
            this.TxtEmpCode.Size = new System.Drawing.Size(73, 20);
            this.TxtEmpCode.TabIndex = 485;
            this.TxtEmpCode.Tag = "S Location Code";
            this.TxtEmpCode.Visible = false;
            this.TxtEmpCode.DoubleClick += new System.EventHandler(this.TxtEmpCode_DoubleClick_1);
            // 
            // FrmSalaryComparisionReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1052, 457);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtEmpName);
            this.Controls.Add(this.TxtEmpCode);
            this.Controls.Add(this.checkBox1);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.GrdPayMode);
            this.Controls.Add(this.c1FlexGridClassic1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSalaryComparisionReport";
            this.Text = "Salary Comparision Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.frmPayMode_FormClosing);
            this.Load += new System.EventHandler(this.frmPayMode_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.frmPayMode_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPayMode)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPayMode;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblYear;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic c1FlexGridClassic1;
        private System.Windows.Forms.CheckBox checkBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.TextBox TxtEmpCode;
    }
}