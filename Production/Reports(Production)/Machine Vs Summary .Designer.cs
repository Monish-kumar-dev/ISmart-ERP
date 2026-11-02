namespace SWOT_MFG
{
    partial class MachineVsSummary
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MachineVsSummary));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label6 = new System.Windows.Forms.Label();
            this.LblFrmDte = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.ChkAllShift = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.ChklistShift = new System.Windows.Forms.CheckedListBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ChkCategoryAll = new System.Windows.Forms.CheckBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListCategory = new System.Windows.Forms.CheckedListBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.Cmbmonth = new System.Windows.Forms.ComboBox();
            this.BtnExprt = new System.Windows.Forms.Button();
            this.BtnAction = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.GridMacnesum = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridMacnesum)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.LblFrmDte);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Controls.Add(this.ChkAllShift);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.ChklistShift);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.ChkCategoryAll);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.ChkListCategory);
            this.groupBox1.Controls.Add(this.TxtYear);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.Cmbmonth);
            this.groupBox1.Controls.Add(this.BtnExprt);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(996, 116);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(801, 60);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(16, 20);
            this.DTP2.TabIndex = 6822;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(798, 82);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 6821;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(653, 62);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(55, 13);
            this.label6.TabIndex = 6820;
            this.label6.Text = "To Date  :";
            this.label6.Visible = false;
            // 
            // LblFrmDte
            // 
            this.LblFrmDte.AutoSize = true;
            this.LblFrmDte.Location = new System.Drawing.Point(642, 84);
            this.LblFrmDte.Name = "LblFrmDte";
            this.LblFrmDte.Size = new System.Drawing.Size(65, 13);
            this.LblFrmDte.TabIndex = 6819;
            this.LblFrmDte.Text = "From Date  :";
            this.LblFrmDte.Visible = false;
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Location = new System.Drawing.Point(714, 60);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(100, 20);
            this.TxtToDate.TabIndex = 6818;
            this.TxtToDate.Visible = false;
            this.TxtToDate.TextChanged += new System.EventHandler(this.TxtToDate_TextChanged);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Location = new System.Drawing.Point(714, 82);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(100, 20);
            this.TxtFromDate.TabIndex = 6817;
            this.TxtFromDate.Visible = false;
            this.TxtFromDate.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // ChkAllShift
            // 
            this.ChkAllShift.AutoSize = true;
            this.ChkAllShift.Location = new System.Drawing.Point(28, 89);
            this.ChkAllShift.Name = "ChkAllShift";
            this.ChkAllShift.Size = new System.Drawing.Size(37, 17);
            this.ChkAllShift.TabIndex = 6816;
            this.ChkAllShift.Text = "All";
            this.ChkAllShift.UseVisualStyleBackColor = true;
            this.ChkAllShift.CheckedChanged += new System.EventHandler(this.ChkAllShift_CheckedChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(25, 60);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(37, 14);
            this.label4.TabIndex = 6814;
            this.label4.Text = "Shift :";
            // 
            // ChklistShift
            // 
            this.ChklistShift.FormattingEnabled = true;
            this.ChklistShift.Location = new System.Drawing.Point(67, 57);
            this.ChklistShift.Name = "ChklistShift";
            this.ChklistShift.ScrollAlwaysVisible = true;
            this.ChklistShift.Size = new System.Drawing.Size(172, 49);
            this.ChklistShift.TabIndex = 6815;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Detailed",
            "Summary"});
            this.CmbType.Location = new System.Drawing.Point(582, 12);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(129, 21);
            this.CmbType.TabIndex = 6810;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(538, 14);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(37, 14);
            this.label3.TabIndex = 6809;
            this.label3.Text = "Type :";
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(299, 86);
            this.ChkCategoryAll.Name = "ChkCategoryAll";
            this.ChkCategoryAll.Size = new System.Drawing.Size(37, 17);
            this.ChkCategoryAll.TabIndex = 6808;
            this.ChkCategoryAll.Text = "All";
            this.ChkCategoryAll.UseVisualStyleBackColor = true;
            this.ChkCategoryAll.CheckedChanged += new System.EventHandler(this.ChkCategoryAll_CheckedChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(306, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(35, 13);
            this.label2.TabIndex = 6799;
            this.label2.Text = "Year :";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(282, 60);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(60, 14);
            this.LblEntryNo.TabIndex = 6806;
            this.LblEntryNo.Text = "Machine :";
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(347, 57);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(172, 49);
            this.ChkListCategory.TabIndex = 6807;
            // 
            // TxtYear
            // 
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(347, 13);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(66, 20);
            this.TxtYear.TabIndex = 6798;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(24, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(43, 13);
            this.label1.TabIndex = 6797;
            this.label1.Text = "Month :";
            // 
            // Cmbmonth
            // 
            this.Cmbmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbmonth.FormattingEnabled = true;
            this.Cmbmonth.Items.AddRange(new object[] {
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
            this.Cmbmonth.Location = new System.Drawing.Point(67, 12);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(156, 21);
            this.Cmbmonth.TabIndex = 6796;
            // 
            // BtnExprt
            // 
            this.BtnExprt.Image = ((System.Drawing.Image)(resources.GetObject("BtnExprt.Image")));
            this.BtnExprt.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnExprt.Location = new System.Drawing.Point(917, 5);
            this.BtnExprt.Name = "BtnExprt";
            this.BtnExprt.Size = new System.Drawing.Size(67, 35);
            this.BtnExprt.TabIndex = 6795;
            this.BtnExprt.Text = "Export";
            this.BtnExprt.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnExprt.UseVisualStyleBackColor = true;
            this.BtnExprt.Click += new System.EventHandler(this.BtnExprt_Click);
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(772, 5);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6793;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.Image")));
            this.BtnRefresh.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefresh.Location = new System.Drawing.Point(845, 5);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(67, 35);
            this.BtnRefresh.TabIndex = 6794;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // GridMacnesum
            // 
            this.GridMacnesum.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GridMacnesum.BackColor = System.Drawing.Color.White;
            this.GridMacnesum.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GridMacnesum.BackColorFixed = System.Drawing.Color.LightBlue;
            this.GridMacnesum.BackColorSel = System.Drawing.Color.OliveDrab;
            this.GridMacnesum.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridMacnesum.Cols = 14;
            this.GridMacnesum.ColumnInfo = resources.GetString("GridMacnesum.ColumnInfo");
            this.GridMacnesum.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridMacnesum.FixedCols = 0;
            this.GridMacnesum.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GridMacnesum.ForeColor = System.Drawing.Color.Black;
            this.GridMacnesum.ForeColorFixed = System.Drawing.Color.Black;
            this.GridMacnesum.ForeColorSel = System.Drawing.Color.White;
            this.GridMacnesum.GridColor = System.Drawing.Color.Silver;
            this.GridMacnesum.GridColorFixed = System.Drawing.Color.Black;
            this.GridMacnesum.Location = new System.Drawing.Point(0, 116);
            this.GridMacnesum.Name = "GridMacnesum";
            this.GridMacnesum.NodeClosedPicture = null;
            this.GridMacnesum.NodeOpenPicture = null;
            this.GridMacnesum.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GridMacnesum.OutlineCol = 0;
            this.GridMacnesum.Rows = 1;
            this.GridMacnesum.Size = new System.Drawing.Size(996, 344);
            this.GridMacnesum.StyleInfo = resources.GetString("GridMacnesum.StyleInfo");
            this.GridMacnesum.TabIndex = 2;
            this.GridMacnesum.Tree.Column = 0;
            this.GridMacnesum.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GridMacnesum.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // MachineVsSummary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(996, 460);
            this.Controls.Add(this.GridMacnesum);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "MachineVsSummary";
            this.Text = "Machine Vs Summary";
            this.Load += new System.EventHandler(this.MachineVsSummary_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridMacnesum)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.CheckBox ChkAllShift;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckedListBox ChklistShift;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckBox ChkCategoryAll;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCategory;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.Button BtnExprt;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button BtnRefresh;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridMacnesum;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblFrmDte;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
    }
}