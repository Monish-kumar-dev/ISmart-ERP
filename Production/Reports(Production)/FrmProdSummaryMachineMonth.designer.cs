namespace SWOT_MFG
{
    partial class FrmProdSummaryMachineMonth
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProdSummaryMachineMonth));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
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
            this.button2 = new System.Windows.Forms.Button();
            this.BtnAction = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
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
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1146, 116);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // ChkAllShift
            // 
            this.ChkAllShift.AutoSize = true;
            this.ChkAllShift.Location = new System.Drawing.Point(12, 77);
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
            this.label4.Location = new System.Drawing.Point(13, 48);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(37, 14);
            this.label4.TabIndex = 6814;
            this.label4.Text = "Shift :";
            // 
            // ChklistShift
            // 
            this.ChklistShift.FormattingEnabled = true;
            this.ChklistShift.Location = new System.Drawing.Point(53, 47);
            this.ChklistShift.Name = "ChklistShift";
            this.ChklistShift.ScrollAlwaysVisible = true;
            this.ChklistShift.Size = new System.Drawing.Size(172, 64);
            this.ChklistShift.TabIndex = 6815;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Detailed",
            "Summary"});
            this.CmbType.Location = new System.Drawing.Point(723, 23);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(129, 21);
            this.CmbType.TabIndex = 6810;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(679, 25);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(37, 14);
            this.label3.TabIndex = 6809;
            this.label3.Text = "Type :";
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(438, 49);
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
            this.label2.Location = new System.Drawing.Point(278, 22);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(35, 13);
            this.label2.TabIndex = 6799;
            this.label2.Text = "Year :";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(418, 21);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(60, 14);
            this.LblEntryNo.TabIndex = 6806;
            this.LblEntryNo.Text = "Machine :";
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(483, 19);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(172, 64);
            this.ChkListCategory.TabIndex = 6807;
            // 
            // TxtYear
            // 
            this.TxtYear.Location = new System.Drawing.Point(317, 19);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(66, 20);
            this.TxtYear.TabIndex = 6798;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(7, 23);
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
            this.Cmbmonth.Location = new System.Drawing.Point(53, 19);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(156, 21);
            this.Cmbmonth.TabIndex = 6796;
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(1024, 19);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(67, 35);
            this.button2.TabIndex = 6795;
            this.button2.Text = "Export";
            this.button2.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // BtnAction
            // 
            this.BtnAction.Image = ((System.Drawing.Image)(resources.GetObject("BtnAction.Image")));
            this.BtnAction.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnAction.Location = new System.Drawing.Point(878, 19);
            this.BtnAction.Name = "BtnAction";
            this.BtnAction.Size = new System.Drawing.Size(67, 35);
            this.BtnAction.TabIndex = 6793;
            this.BtnAction.Text = "Action";
            this.BtnAction.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.BtnAction.UseVisualStyleBackColor = true;
            this.BtnAction.Click += new System.EventHandler(this.BtnAction_Click);
            // 
            // button3
            // 
            this.button3.Image = ((System.Drawing.Image)(resources.GetObject("button3.Image")));
            this.button3.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button3.Location = new System.Drawing.Point(951, 19);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 6794;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 116);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1146, 499);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GrdSummary.BackColorFixed = System.Drawing.Color.LightBlue;
            this.GrdSummary.BackColorSel = System.Drawing.Color.OliveDrab;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 14;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSummary.FixedCols = 0;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.White;
            this.GrdSummary.GridColor = System.Drawing.Color.Silver;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(3, 16);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(1140, 480);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.TabIndex = 1;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdSummary.Click += new System.EventHandler(this.GrdSummary_Click);
            this.GrdSummary.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSummary_KeyDown);
            // 
            // FrmProdSummaryMachineMonth
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1146, 615);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmProdSummaryMachineMonth";
            this.Tag = "Machine Production Summary";
            this.Text = "Machine Production Summary";
            this.Load += new System.EventHandler(this.FrmProdSummaryOpeartionMonth_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button button3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        private System.Windows.Forms.CheckBox ChkCategoryAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCategory;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckBox ChkAllShift;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckedListBox ChklistShift;
    }
}