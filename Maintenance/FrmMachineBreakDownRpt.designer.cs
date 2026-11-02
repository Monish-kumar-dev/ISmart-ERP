namespace SWOT_MFG
{
    partial class FrmMachineBreakDownRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMachineBreakDownRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkRejAll = new System.Windows.Forms.CheckBox();
            this.label4 = new System.Windows.Forms.Label();
            this.ChkListRejType = new System.Windows.Forms.CheckedListBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.txtFromDate = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.CmbRType = new System.Windows.Forms.ComboBox();
            this.ChktypeAll = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ChkListType = new System.Windows.Forms.CheckedListBox();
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
            this.GrdSummary = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkRejAll);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.ChkListRejType);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.txtFromDate);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.CmbRType);
            this.groupBox1.Controls.Add(this.ChktypeAll);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.ChkListType);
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
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1099, 85);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // ChkRejAll
            // 
            this.ChkRejAll.AutoSize = true;
            this.ChkRejAll.Location = new System.Drawing.Point(982, 42);
            this.ChkRejAll.Name = "ChkRejAll";
            this.ChkRejAll.Size = new System.Drawing.Size(37, 17);
            this.ChkRejAll.TabIndex = 6833;
            this.ChkRejAll.Text = "All";
            this.ChkRejAll.UseVisualStyleBackColor = true;
            this.ChkRejAll.Visible = false;
            this.ChkRejAll.CheckedChanged += new System.EventHandler(this.ChkRejAll_CheckedChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(873, 43);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(57, 14);
            this.label4.TabIndex = 6831;
            this.label4.Text = "Rej Type :";
            this.label4.Visible = false;
            // 
            // ChkListRejType
            // 
            this.ChkListRejType.FormattingEnabled = true;
            this.ChkListRejType.Items.AddRange(new object[] {
            "Scrap",
            "Rework",
            "Both"});
            this.ChkListRejType.Location = new System.Drawing.Point(852, 28);
            this.ChkListRejType.Name = "ChkListRejType";
            this.ChkListRejType.ScrollAlwaysVisible = true;
            this.ChkListRejType.Size = new System.Drawing.Size(118, 34);
            this.ChkListRejType.TabIndex = 6832;
            this.ChkListRejType.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(341, 20);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 6819;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(187, 20);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 6818;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(255, 20);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(87, 21);
            this.TxtToDate.TabIndex = 6817;
            // 
            // txtFromDate
            // 
            this.txtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFromDate.Location = new System.Drawing.Point(98, 20);
            this.txtFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtFromDate.Name = "txtFromDate";
            this.txtFromDate.Size = new System.Drawing.Size(89, 21);
            this.txtFromDate.TabIndex = 6816;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(224, 23);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(27, 15);
            this.label13.TabIndex = 6815;
            this.label13.Text = "To :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.Location = new System.Drawing.Point(53, 23);
            this.label14.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(42, 15);
            this.label14.TabIndex = 6814;
            this.label14.Text = "From :";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(959, 37);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(37, 13);
            this.label12.TabIndex = 6813;
            this.label12.Text = "Type :";
            this.label12.Visible = false;
            // 
            // CmbRType
            // 
            this.CmbRType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRType.FormattingEnabled = true;
            this.CmbRType.Items.AddRange(new object[] {
            "Month Wise",
            "Day Wise"});
            this.CmbRType.Location = new System.Drawing.Point(911, 22);
            this.CmbRType.Name = "CmbRType";
            this.CmbRType.Size = new System.Drawing.Size(123, 21);
            this.CmbRType.TabIndex = 6812;
            this.CmbRType.Visible = false;
            this.CmbRType.SelectedIndexChanged += new System.EventHandler(this.CmbRType_SelectedIndexChanged);
            // 
            // ChktypeAll
            // 
            this.ChktypeAll.AutoSize = true;
            this.ChktypeAll.Location = new System.Drawing.Point(959, 42);
            this.ChktypeAll.Name = "ChktypeAll";
            this.ChktypeAll.Size = new System.Drawing.Size(37, 17);
            this.ChktypeAll.TabIndex = 6811;
            this.ChktypeAll.Text = "All";
            this.ChktypeAll.UseVisualStyleBackColor = true;
            this.ChktypeAll.Visible = false;
            this.ChktypeAll.CheckedChanged += new System.EventHandler(this.ChktypeAll_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(933, 32);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(73, 14);
            this.label3.TabIndex = 6809;
            this.label3.Text = "Report Type:";
            this.label3.Visible = false;
            // 
            // ChkListType
            // 
            this.ChkListType.FormattingEnabled = true;
            this.ChkListType.Items.AddRange(new object[] {
            "Final Inspection",
            "Inprocess Inspection",
            "SubContractor Inspection"});
            this.ChkListType.Location = new System.Drawing.Point(835, 12);
            this.ChkListType.Name = "ChkListType";
            this.ChkListType.ScrollAlwaysVisible = true;
            this.ChkListType.Size = new System.Drawing.Size(172, 64);
            this.ChkListType.TabIndex = 6810;
            this.ChkListType.Visible = false;
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(891, 42);
            this.ChkCategoryAll.Name = "ChkCategoryAll";
            this.ChkCategoryAll.Size = new System.Drawing.Size(37, 17);
            this.ChkCategoryAll.TabIndex = 445;
            this.ChkCategoryAll.Text = "All";
            this.ChkCategoryAll.UseVisualStyleBackColor = true;
            this.ChkCategoryAll.Visible = false;
            this.ChkCategoryAll.CheckedChanged += new System.EventHandler(this.ChkCategoryAll_CheckedChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(216, 53);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(35, 13);
            this.label2.TabIndex = 6799;
            this.label2.Text = "Year :";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(956, 29);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(37, 14);
            this.LblEntryNo.TabIndex = 443;
            this.LblEntryNo.Text = "Type :";
            this.LblEntryNo.Visible = false;
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(834, 16);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(172, 64);
            this.ChkListCategory.TabIndex = 444;
            this.ChkListCategory.Visible = false;
            // 
            // TxtYear
            // 
            this.TxtYear.Location = new System.Drawing.Point(255, 51);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(66, 20);
            this.TxtYear.TabIndex = 6798;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(52, 54);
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
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.Cmbmonth.Location = new System.Drawing.Point(98, 50);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(114, 21);
            this.Cmbmonth.TabIndex = 6796;
            this.Cmbmonth.SelectedIndexChanged += new System.EventHandler(this.Cmbmonth_SelectedIndexChanged);
            this.Cmbmonth.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Cmbmonth_KeyDown);
            this.Cmbmonth.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Cmbmonth_KeyPress);
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(599, 19);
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
            this.BtnAction.Location = new System.Drawing.Point(453, 19);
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
            this.button3.Location = new System.Drawing.Point(526, 19);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(67, 35);
            this.button3.TabIndex = 6794;
            this.button3.Text = "Refresh";
            this.button3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.White;
            this.GrdSummary.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdSummary.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdSummary.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 14;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.FixedCols = 0;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdSummary.GridColor = System.Drawing.Color.Wheat;
            this.GrdSummary.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(3, 16);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NodeClosedPicture = null;
            this.GrdSummary.NodeOpenPicture = null;
            this.GrdSummary.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdSummary.OutlineCol = 0;
            this.GrdSummary.Rows = 1;
            this.GrdSummary.Size = new System.Drawing.Size(1090, 512);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.TabIndex = 1;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Location = new System.Drawing.Point(0, 83);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1099, 531);
            this.groupBox2.TabIndex = 2;
            this.groupBox2.TabStop = false;
            this.groupBox2.Enter += new System.EventHandler(this.groupBox2_Enter);
            // 
            // FrmMachineBreakDownRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1100, 616);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmMachineBreakDownRpt";
            this.Tag = "Machine Break down Rpt";
            this.Text = "Machine Break down Rpt";
            this.Load += new System.EventHandler(this.FrmRejectionReasonMonth_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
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
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.CheckBox ChktypeAll;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckedListBox ChkListType;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.ComboBox CmbRType;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox txtFromDate;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.CheckBox ChkRejAll;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.CheckedListBox ChkListRejType;
    }
}