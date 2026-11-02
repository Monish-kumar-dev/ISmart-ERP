namespace SWOT_MFG
{
    partial class FrmPlanVsActualReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPlanVsActualReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtJobcardNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblToDt = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDt = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.ChkShift = new System.Windows.Forms.CheckBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ChklistShift = new System.Windows.Forms.CheckedListBox();
            this.ChkCategoryAll = new System.Windows.Forms.CheckBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListCategory = new System.Windows.Forms.CheckedListBox();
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
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtJobcardNo);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblToDt);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblFromDt);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.LblLocCode);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this.ChkShift);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.ChklistShift);
            this.groupBox1.Controls.Add(this.ChkCategoryAll);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.ChkListCategory);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnAction);
            this.groupBox1.Controls.Add(this.button3);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1082, 127);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(23, 75);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(78, 15);
            this.label2.TabIndex = 6834;
            this.label2.Text = "JobCard No :";
            // 
            // TxtJobcardNo
            // 
            this.TxtJobcardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobcardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobcardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobcardNo.Location = new System.Drawing.Point(108, 73);
            this.TxtJobcardNo.Name = "TxtJobcardNo";
            this.TxtJobcardNo.ReadOnly = true;
            this.TxtJobcardNo.Size = new System.Drawing.Size(272, 21);
            this.TxtJobcardNo.TabIndex = 6833;
            this.TxtJobcardNo.Tag = "";
            this.TxtJobcardNo.DoubleClick += new System.EventHandler(this.TxtJobcardNo_DoubleClick);
            this.TxtJobcardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobcardNo_KeyDown);
            this.TxtJobcardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobcardNo_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(32, 47);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(69, 15);
            this.label1.TabIndex = 6832;
            this.label1.Text = "Item Code :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Enabled = false;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(207, 45);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(173, 21);
            this.TxtItemName.TabIndex = 6831;
            this.TxtItemName.Tag = "";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(109, 45);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtItemCode.MaxLength = 100;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(101, 21);
            this.TxtItemCode.TabIndex = 6830;
            this.TxtItemCode.TabStop = false;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(254, 99);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 6829;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(211, 102);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(37, 13);
            this.LblToDt.TabIndex = 6828;
            this.LblToDt.Text = "ToDt :";
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(107, 99);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 6827;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblFromDt
            // 
            this.LblFromDt.AutoSize = true;
            this.LblFromDt.Location = new System.Drawing.Point(54, 102);
            this.LblFromDt.Name = "LblFromDt";
            this.LblFromDt.Size = new System.Drawing.Size(47, 13);
            this.LblFromDt.TabIndex = 6826;
            this.LblFromDt.Text = "FromDt :";
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(189, 19);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(191, 21);
            this.TxtLocName.TabIndex = 6817;
            this.TxtLocName.Tag = "";
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(13, 21);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 6816;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(109, 19);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 6815;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // ChkShift
            // 
            this.ChkShift.AutoSize = true;
            this.ChkShift.Location = new System.Drawing.Point(389, 48);
            this.ChkShift.Name = "ChkShift";
            this.ChkShift.Size = new System.Drawing.Size(37, 17);
            this.ChkShift.TabIndex = 6814;
            this.ChkShift.Text = "All";
            this.ChkShift.UseVisualStyleBackColor = true;
            this.ChkShift.CheckedChanged += new System.EventHandler(this.ChkShift_CheckedChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(390, 16);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(37, 14);
            this.label3.TabIndex = 6812;
            this.label3.Text = "Shift :";
            // 
            // ChklistShift
            // 
            this.ChklistShift.FormattingEnabled = true;
            this.ChklistShift.Location = new System.Drawing.Point(430, 16);
            this.ChklistShift.Name = "ChklistShift";
            this.ChklistShift.ScrollAlwaysVisible = true;
            this.ChklistShift.Size = new System.Drawing.Size(172, 94);
            this.ChklistShift.TabIndex = 6813;
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(640, 45);
            this.ChkCategoryAll.Name = "ChkCategoryAll";
            this.ChkCategoryAll.Size = new System.Drawing.Size(37, 17);
            this.ChkCategoryAll.TabIndex = 6808;
            this.ChkCategoryAll.Text = "All";
            this.ChkCategoryAll.UseVisualStyleBackColor = true;
            this.ChkCategoryAll.CheckedChanged += new System.EventHandler(this.ChkCategoryAll_CheckedChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(615, 15);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(60, 14);
            this.LblEntryNo.TabIndex = 6806;
            this.LblEntryNo.Text = "Machine :";
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(685, 15);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(172, 94);
            this.ChkListCategory.TabIndex = 6807;
            // 
            // button2
            // 
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button2.Location = new System.Drawing.Point(1012, 19);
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
            this.BtnAction.Location = new System.Drawing.Point(866, 19);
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
            this.button3.Location = new System.Drawing.Point(939, 19);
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
            this.groupBox2.Location = new System.Drawing.Point(0, 127);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1082, 359);
            this.groupBox2.TabIndex = 2;
            this.groupBox2.TabStop = false;
            // 
            // GrdSummary
            // 
            this.GrdSummary.AutoResize = true;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.BackColorAlternate = System.Drawing.Color.Transparent;
            this.GrdSummary.BackColorFixed = System.Drawing.Color.LightBlue;
            this.GrdSummary.BackColorSel = System.Drawing.Color.OliveDrab;
            this.GrdSummary.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSummary.Cols = 0;
            this.GrdSummary.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.GrdSummary.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSummary.FixedCols = 0;
            this.GrdSummary.FixedRows = 3;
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
            this.GrdSummary.Rows = 3;
            this.GrdSummary.Size = new System.Drawing.Size(1076, 340);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.TabIndex = 5;
            this.GrdSummary.Tree.Column = 0;
            this.GrdSummary.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdSummary.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmPlanVsActualReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1082, 486);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPlanVsActualReport";
            this.Text = "Plan Vs Actual ";
            this.Load += new System.EventHandler(this.FrmPlanVsActualReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.CheckBox ChkShift;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.CheckedListBox ChklistShift;
        private System.Windows.Forms.CheckBox ChkCategoryAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCategory;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button BtnAction;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.TextBox TxtLocName;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFromDt;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSummary;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtJobcardNo;
        public System.Windows.Forms.Label label2;
    }
}