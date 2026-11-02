namespace SWOT_MFG
{
    partial class frmCostCenterRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmCostCenterRpt));
            this.grpOpt = new System.Windows.Forms.GroupBox();
            this.ChkProductList = new System.Windows.Forms.CheckedListBox();
            this.chkALLCate = new System.Windows.Forms.CheckBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.Progress = new System.Windows.Forms.ProgressBar();
            this.DTPFromDt = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnShow = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.DtpToDate = new System.Windows.Forms.DateTimePicker();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.GrdCostCenter = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.PnlPend = new System.Windows.Forms.Panel();
            this.label3 = new System.Windows.Forms.Label();
            this.FlxGrdPend = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.PicClose = new System.Windows.Forms.PictureBox();
            this.grpOpt.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenter)).BeginInit();
            this.PnlPend.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPend)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.PicClose)).BeginInit();
            this.SuspendLayout();
            // 
            // grpOpt
            // 
            this.grpOpt.Controls.Add(this.ChkProductList);
            this.grpOpt.Controls.Add(this.chkALLCate);
            this.grpOpt.Controls.Add(this.btnRefresh);
            this.grpOpt.Controls.Add(this.Progress);
            this.grpOpt.Controls.Add(this.DTPFromDt);
            this.grpOpt.Controls.Add(this.label2);
            this.grpOpt.Controls.Add(this.label1);
            this.grpOpt.Controls.Add(this.BtnShow);
            this.grpOpt.Controls.Add(this.BtnExcelExport);
            this.grpOpt.Controls.Add(this.BtnPrint);
            this.grpOpt.Controls.Add(this.DtpToDate);
            this.grpOpt.Location = new System.Drawing.Point(0, -5);
            this.grpOpt.Name = "grpOpt";
            this.grpOpt.Size = new System.Drawing.Size(1265, 77);
            this.grpOpt.TabIndex = 0;
            this.grpOpt.TabStop = false;
            // 
            // ChkProductList
            // 
            this.ChkProductList.BackColor = System.Drawing.Color.White;
            this.ChkProductList.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.ChkProductList.FormattingEnabled = true;
            this.ChkProductList.Location = new System.Drawing.Point(381, 21);
            this.ChkProductList.Name = "ChkProductList";
            this.ChkProductList.Size = new System.Drawing.Size(225, 53);
            this.ChkProductList.TabIndex = 440;
            // 
            // chkALLCate
            // 
            this.chkALLCate.AutoSize = true;
            this.chkALLCate.Location = new System.Drawing.Point(325, 56);
            this.chkALLCate.Name = "chkALLCate";
            this.chkALLCate.Size = new System.Drawing.Size(45, 17);
            this.chkALLCate.TabIndex = 439;
            this.chkALLCate.Text = "ALL";
            this.chkALLCate.UseVisualStyleBackColor = true;
            this.chkALLCate.CheckedChanged += new System.EventHandler(this.chkALLCate_CheckedChanged);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(723, 25);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(98, 28);
            this.btnRefresh.TabIndex = 438;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // Progress
            // 
            this.Progress.Location = new System.Drawing.Point(909, 26);
            this.Progress.Name = "Progress";
            this.Progress.Size = new System.Drawing.Size(348, 23);
            this.Progress.TabIndex = 437;
            // 
            // DTPFromDt
            // 
            this.DTPFromDt.CustomFormat = "dd/MM/yyyy";
            this.DTPFromDt.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTPFromDt.Location = new System.Drawing.Point(85, 29);
            this.DTPFromDt.Name = "DTPFromDt";
            this.DTPFromDt.Size = new System.Drawing.Size(106, 22);
            this.DTPFromDt.TabIndex = 384;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(202, 31);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 383;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(10, 31);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 382;
            this.label1.Text = "From Date :";
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(612, 25);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(106, 28);
            this.BtnShow.TabIndex = 135;
            this.BtnShow.Text = "Sho&w";
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(826, 25);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 134;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(864, 25);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 133;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // DtpToDate
            // 
            this.DtpToDate.CustomFormat = "dd/MM/yyyy";
            this.DtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DtpToDate.Location = new System.Drawing.Point(264, 29);
            this.DtpToDate.Name = "DtpToDate";
            this.DtpToDate.Size = new System.Drawing.Size(106, 22);
            this.DtpToDate.TabIndex = 131;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.GrdCostCenter);
            this.groupBox1.Controls.Add(this.PnlPend);
            this.groupBox1.Location = new System.Drawing.Point(0, 70);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1264, 477);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // GrdCostCenter
            // 
            this.GrdCostCenter.BackColorAlternate = System.Drawing.Color.Azure;
            this.GrdCostCenter.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdCostCenter.Cols = 1;
            this.GrdCostCenter.ColumnInfo = "1,0,0,0,0,95,Columns:";
            this.GrdCostCenter.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdCostCenter.ExtendLastCol = true;
            this.GrdCostCenter.FixedCols = 0;
            this.GrdCostCenter.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdCostCenter.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdCostCenter.Location = new System.Drawing.Point(3, 18);
            this.GrdCostCenter.Name = "GrdCostCenter";
            this.GrdCostCenter.NodeClosedPicture = null;
            this.GrdCostCenter.NodeOpenPicture = null;
            this.GrdCostCenter.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdCostCenter.OutlineCol = -1;
            this.GrdCostCenter.RowHeightMin = 22;
            this.GrdCostCenter.Rows = 1;
            this.GrdCostCenter.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.GrdCostCenter.ShowCellLabels = true;
            this.GrdCostCenter.Size = new System.Drawing.Size(1258, 456);
            this.GrdCostCenter.StyleInfo = resources.GetString("GrdCostCenter.StyleInfo");
            this.GrdCostCenter.TabIndex = 5;
            this.GrdCostCenter.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdCostCenter.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdCostCenter.Click += new System.EventHandler(this.GrdCostCenter_Click);
            this.GrdCostCenter.DoubleClick += new System.EventHandler(this.GrdCostCenter_DoubleClick);
            this.GrdCostCenter.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdCostCenter_KeyPress);
            // 
            // PnlPend
            // 
            this.PnlPend.Controls.Add(this.label3);
            this.PnlPend.Controls.Add(this.FlxGrdPend);
            this.PnlPend.Controls.Add(this.PicClose);
            this.PnlPend.Location = new System.Drawing.Point(320, 25);
            this.PnlPend.Name = "PnlPend";
            this.PnlPend.Size = new System.Drawing.Size(624, 426);
            this.PnlPend.TabIndex = 6;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(230, 4);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(165, 20);
            this.label3.TabIndex = 7;
            this.label3.Text = "Voucher Difference";
            // 
            // FlxGrdPend
            // 
            this.FlxGrdPend.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdPend.Cols = 1;
            this.FlxGrdPend.ColumnInfo = "1,0,0,0,0,95,Columns:";
            this.FlxGrdPend.ExtendLastCol = true;
            this.FlxGrdPend.FixedCols = 0;
            this.FlxGrdPend.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdPend.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxGrdPend.Location = new System.Drawing.Point(23, 36);
            this.FlxGrdPend.Name = "FlxGrdPend";
            this.FlxGrdPend.NodeClosedPicture = null;
            this.FlxGrdPend.NodeOpenPicture = null;
            this.FlxGrdPend.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.FlxGrdPend.OutlineCol = -1;
            this.FlxGrdPend.RowHeightMin = 22;
            this.FlxGrdPend.Rows = 1;
            this.FlxGrdPend.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlxGrdPend.ShowCellLabels = true;
            this.FlxGrdPend.Size = new System.Drawing.Size(572, 383);
            this.FlxGrdPend.TabIndex = 6;
            this.FlxGrdPend.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.FlxGrdPend.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // PicClose
            // 
            this.PicClose.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.PicClose.Image = ((System.Drawing.Image)(resources.GetObject("PicClose.Image")));
            this.PicClose.Location = new System.Drawing.Point(591, 0);
            this.PicClose.Name = "PicClose";
            this.PicClose.Size = new System.Drawing.Size(33, 33);
            this.PicClose.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage;
            this.PicClose.TabIndex = 0;
            this.PicClose.TabStop = false;
            this.PicClose.Click += new System.EventHandler(this.PicClose_Click);
            // 
            // frmCostCenterRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1267, 551);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.grpOpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmCostCenterRpt";
            this.Text = "Cost Center";
            this.Load += new System.EventHandler(this.frmCostCenterRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.frmCostCenterRpt_KeyPress);
            this.grpOpt.ResumeLayout(false);
            this.grpOpt.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenter)).EndInit();
            this.PnlPend.ResumeLayout(false);
            this.PnlPend.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPend)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.PicClose)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox grpOpt;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DtpToDate;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdCostCenter;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTPFromDt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ProgressBar Progress;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.CheckedListBox ChkProductList;
        private System.Windows.Forms.CheckBox chkALLCate;
        private System.Windows.Forms.Panel PnlPend;
        private System.Windows.Forms.PictureBox PicClose;
        private System.Windows.Forms.Label label3;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdPend;
    }
}