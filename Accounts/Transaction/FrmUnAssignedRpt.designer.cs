namespace SWOT_MFG
{
    partial class FrmUnAssignedRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmUnAssignedRpt));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrdTrans = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.GrdMisstrans = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.FlxUnAssignedRpt = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.RbtnTracking = new System.Windows.Forms.RadioButton();
            this.GrpTrans = new System.Windows.Forms.GroupBox();
            this.RndUnAssig = new System.Windows.Forms.RadioButton();
            this.RndUnBalanced = new System.Windows.Forms.RadioButton();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.dtpStockDate = new System.Windows.Forms.DateTimePicker();
            this.lblStockDate = new System.Windows.Forms.Label();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrans)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMisstrans)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxUnAssignedRpt)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.GrpOptions.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrdTrans);
            this.GrpReport.Controls.Add(this.GrdMisstrans);
            this.GrpReport.Controls.Add(this.FlxUnAssignedRpt);
            this.GrpReport.Location = new System.Drawing.Point(0, 56);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1010, 411);
            this.GrpReport.TabIndex = 3;
            this.GrpReport.TabStop = false;
            // 
            // GrdTrans
            // 
            this.GrdTrans.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdTrans.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.GrdTrans.BackColorBkg = System.Drawing.Color.Lavender;
            this.GrdTrans.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdTrans.BackColorSel = System.Drawing.Color.Teal;
            this.GrdTrans.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdTrans.Cols = 1;
            this.GrdTrans.ColumnInfo = "1,0,0,0,0,100,Columns:0{Style:\"Margins:1, 0, 0, 0;TextEffect:Flat;TextDirection:N" +
    "ormal;Trimming:None;\";}\t";
            this.GrdTrans.ExtendLastCol = true;
            this.GrdTrans.FixedCols = 0;
            this.GrdTrans.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTrans.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdTrans.ForeColorFixed = System.Drawing.Color.White;
            this.GrdTrans.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.GrdTrans.GridColor = System.Drawing.Color.RoyalBlue;
            this.GrdTrans.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTrans.Location = new System.Drawing.Point(12, 11);
            this.GrdTrans.Name = "GrdTrans";
            this.GrdTrans.NodeClosedPicture = null;
            this.GrdTrans.NodeOpenPicture = null;
            this.GrdTrans.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdTrans.OutlineCol = -1;
            this.GrdTrans.RowHeightMin = 20;
            this.GrdTrans.Rows = 1;
            this.GrdTrans.Size = new System.Drawing.Size(512, 382);
            this.GrdTrans.StyleInfo = resources.GetString("GrdTrans.StyleInfo");
            this.GrdTrans.TabIndex = 5;
            this.GrdTrans.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdTrans.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdTrans.Visible = false;
            this.GrdTrans.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTrans_KeyDown);
            this.GrdTrans.KeyUp += new System.Windows.Forms.KeyEventHandler(this.GrdTrans_KeyUp);
            this.GrdTrans.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdTrans_MouseClick);
            // 
            // GrdMisstrans
            // 
            this.GrdMisstrans.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdMisstrans.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.GrdMisstrans.BackColorBkg = System.Drawing.Color.Lavender;
            this.GrdMisstrans.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdMisstrans.BackColorSel = System.Drawing.Color.Teal;
            this.GrdMisstrans.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdMisstrans.Cols = 1;
            this.GrdMisstrans.ColumnInfo = "1,0,0,0,0,100,Columns:";
            this.GrdMisstrans.ExtendLastCol = true;
            this.GrdMisstrans.FixedCols = 0;
            this.GrdMisstrans.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdMisstrans.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdMisstrans.ForeColorFixed = System.Drawing.Color.White;
            this.GrdMisstrans.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.GrdMisstrans.GridColor = System.Drawing.Color.RoyalBlue;
            this.GrdMisstrans.GridColorFixed = System.Drawing.Color.Black;
            this.GrdMisstrans.Location = new System.Drawing.Point(582, 11);
            this.GrdMisstrans.Name = "GrdMisstrans";
            this.GrdMisstrans.NodeClosedPicture = null;
            this.GrdMisstrans.NodeOpenPicture = null;
            this.GrdMisstrans.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdMisstrans.OutlineCol = -1;
            this.GrdMisstrans.RowHeightMin = 20;
            this.GrdMisstrans.Rows = 1;
            this.GrdMisstrans.Size = new System.Drawing.Size(411, 382);
            this.GrdMisstrans.StyleInfo = resources.GetString("GrdMisstrans.StyleInfo");
            this.GrdMisstrans.TabIndex = 6;
            this.GrdMisstrans.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdMisstrans.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdMisstrans.Visible = false;
            this.GrdMisstrans.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdMisstrans_KeyDown);
            // 
            // FlxUnAssignedRpt
            // 
            this.FlxUnAssignedRpt.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxUnAssignedRpt.Cols = 1;
            this.FlxUnAssignedRpt.ColumnInfo = "1,0,0,0,0,100,Columns:";
            this.FlxUnAssignedRpt.ExtendLastCol = true;
            this.FlxUnAssignedRpt.FixedCols = 0;
            this.FlxUnAssignedRpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxUnAssignedRpt.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxUnAssignedRpt.Location = new System.Drawing.Point(9, 11);
            this.FlxUnAssignedRpt.Name = "FlxUnAssignedRpt";
            this.FlxUnAssignedRpt.NodeClosedPicture = null;
            this.FlxUnAssignedRpt.NodeOpenPicture = null;
            this.FlxUnAssignedRpt.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlxUnAssignedRpt.OutlineCol = -1;
            this.FlxUnAssignedRpt.RowHeightMin = 20;
            this.FlxUnAssignedRpt.Rows = 1;
            this.FlxUnAssignedRpt.Size = new System.Drawing.Size(988, 393);
            this.FlxUnAssignedRpt.StyleInfo = resources.GetString("FlxUnAssignedRpt.StyleInfo");
            this.FlxUnAssignedRpt.TabIndex = 4;
            this.FlxUnAssignedRpt.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlxUnAssignedRpt.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.RbtnTracking);
            this.groupBox1.Controls.Add(this.GrpTrans);
            this.groupBox1.Controls.Add(this.RndUnAssig);
            this.groupBox1.Controls.Add(this.RndUnBalanced);
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(4);
            this.groupBox1.Size = new System.Drawing.Size(1010, 57);
            this.groupBox1.TabIndex = 4;
            this.groupBox1.TabStop = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(837, 24);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 135;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // RbtnTracking
            // 
            this.RbtnTracking.AutoSize = true;
            this.RbtnTracking.Location = new System.Drawing.Point(705, 29);
            this.RbtnTracking.Name = "RbtnTracking";
            this.RbtnTracking.Size = new System.Drawing.Size(85, 19);
            this.RbtnTracking.TabIndex = 4;
            this.RbtnTracking.TabStop = true;
            this.RbtnTracking.Text = "TRACKING";
            this.RbtnTracking.UseVisualStyleBackColor = true;
            this.RbtnTracking.CheckedChanged += new System.EventHandler(this.RbtnTracking_CheckedChanged);
            // 
            // GrpTrans
            // 
            this.GrpTrans.Location = new System.Drawing.Point(45, 13);
            this.GrpTrans.Name = "GrpTrans";
            this.GrpTrans.Size = new System.Drawing.Size(66, 30);
            this.GrpTrans.TabIndex = 5;
            this.GrpTrans.TabStop = false;
            // 
            // RndUnAssig
            // 
            this.RndUnAssig.AutoSize = true;
            this.RndUnAssig.Location = new System.Drawing.Point(455, 31);
            this.RndUnAssig.Name = "RndUnAssig";
            this.RndUnAssig.Size = new System.Drawing.Size(169, 19);
            this.RndUnAssig.TabIndex = 3;
            this.RndUnAssig.TabStop = true;
            this.RndUnAssig.Text = "UN-ASSIGNED LEDGERS";
            this.RndUnAssig.UseVisualStyleBackColor = true;
            this.RndUnAssig.CheckedChanged += new System.EventHandler(this.RndUnAssig_CheckedChanged);
            // 
            // RndUnBalanced
            // 
            this.RndUnBalanced.AutoSize = true;
            this.RndUnBalanced.Location = new System.Drawing.Point(207, 29);
            this.RndUnBalanced.Name = "RndUnBalanced";
            this.RndUnBalanced.Size = new System.Drawing.Size(171, 19);
            this.RndUnBalanced.TabIndex = 2;
            this.RndUnBalanced.TabStop = true;
            this.RndUnBalanced.Text = "UN-BALANCED LEDGERS";
            this.RndUnBalanced.UseVisualStyleBackColor = true;
            this.RndUnBalanced.CheckedChanged += new System.EventHandler(this.RndUnBalanced_CheckedChanged);
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.groupBox1);
            this.GrpOptions.Controls.Add(this.button1);
            this.GrpOptions.Controls.Add(this.BtnShow);
            this.GrpOptions.Controls.Add(this.dtpStockDate);
            this.GrpOptions.Controls.Add(this.lblStockDate);
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1010, 57);
            this.GrpOptions.TabIndex = 2;
            this.GrpOptions.TabStop = false;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.Location = new System.Drawing.Point(378, 19);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(29, 27);
            this.button1.TabIndex = 3;
            this.button1.UseVisualStyleBackColor = true;
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(274, 19);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(96, 27);
            this.BtnShow.TabIndex = 2;
            this.BtnShow.Text = "Show";
            this.BtnShow.UseVisualStyleBackColor = true;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // dtpStockDate
            // 
            this.dtpStockDate.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dtpStockDate.Location = new System.Drawing.Point(143, 22);
            this.dtpStockDate.Name = "dtpStockDate";
            this.dtpStockDate.Size = new System.Drawing.Size(107, 21);
            this.dtpStockDate.TabIndex = 1;
            // 
            // lblStockDate
            // 
            this.lblStockDate.AutoSize = true;
            this.lblStockDate.Location = new System.Drawing.Point(25, 22);
            this.lblStockDate.Name = "lblStockDate";
            this.lblStockDate.Size = new System.Drawing.Size(111, 15);
            this.lblStockDate.TabIndex = 0;
            this.lblStockDate.Text = "Stock Details As on";
            // 
            // FrmUnAssignedRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1013, 492);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmUnAssignedRpt";
            this.Text = "Un-Assigned Ledger";
            this.Activated += new System.EventHandler(this.FrmUnAssignedRpt_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmUnAssignedRpt_FormClosing);
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.FrmUnAssignedRpt_FormClosed);
            this.Load += new System.EventHandler(this.FrmUnAssignedRpt_Load);
            this.GrpReport.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrans)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdMisstrans)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxUnAssignedRpt)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxUnAssignedRpt;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.DateTimePicker dtpStockDate;
        private System.Windows.Forms.Label lblStockDate;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.RadioButton RndUnAssig;
        private System.Windows.Forms.RadioButton RndUnBalanced;
        private System.Windows.Forms.RadioButton RbtnTracking;
        private System.Windows.Forms.GroupBox GrpTrans;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdMisstrans;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTrans;
        private System.Windows.Forms.Button BtnExcelExport;
    }
}