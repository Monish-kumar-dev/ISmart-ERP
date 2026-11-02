namespace SWOT_MFG
{
    partial class frmConsolidatedARDStock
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmConsolidatedARDStock));
            this.grpOpt = new System.Windows.Forms.GroupBox();
            this.BtnShow = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.DtpToDate = new System.Windows.Forms.DateTimePicker();
            this.LblStatusDate = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.FlexStkDet = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.grpOpt.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexStkDet)).BeginInit();
            this.SuspendLayout();
            // 
            // grpOpt
            // 
            this.grpOpt.Controls.Add(this.BtnShow);
            this.grpOpt.Controls.Add(this.BtnExcelExport);
            this.grpOpt.Controls.Add(this.BtnPrint);
            this.grpOpt.Controls.Add(this.DtpToDate);
            this.grpOpt.Controls.Add(this.LblStatusDate);
            this.grpOpt.Dock = System.Windows.Forms.DockStyle.Top;
            this.grpOpt.Location = new System.Drawing.Point(0, 0);
            this.grpOpt.Name = "grpOpt";
            this.grpOpt.Size = new System.Drawing.Size(1232, 67);
            this.grpOpt.TabIndex = 0;
            this.grpOpt.TabStop = false;
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(259, 24);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(106, 28);
            this.BtnShow.TabIndex = 135;
            this.BtnShow.Text = "Show";
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(375, 24);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 134;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(419, 24);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 133;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // DtpToDate
            // 
            this.DtpToDate.CustomFormat = "dd/MM/yyyy";
            this.DtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DtpToDate.Location = new System.Drawing.Point(116, 28);
            this.DtpToDate.Name = "DtpToDate";
            this.DtpToDate.Size = new System.Drawing.Size(106, 22);
            this.DtpToDate.TabIndex = 131;
            // 
            // LblStatusDate
            // 
            this.LblStatusDate.AutoSize = true;
            this.LblStatusDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStatusDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblStatusDate.Location = new System.Drawing.Point(32, 30);
            this.LblStatusDate.Name = "LblStatusDate";
            this.LblStatusDate.Size = new System.Drawing.Size(79, 15);
            this.LblStatusDate.TabIndex = 132;
            this.LblStatusDate.Text = "Stock as on : ";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.FlexStkDet);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.Location = new System.Drawing.Point(0, 67);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1232, 472);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // FlexStkDet
            // 
            this.FlexStkDet.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexStkDet.BackColorFixed = System.Drawing.Color.Lavender;
            this.FlexStkDet.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexStkDet.Cols = 1;
            this.FlexStkDet.ColumnInfo = "1,0,0,0,0,95,Columns:";
            this.FlexStkDet.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexStkDet.ExtendLastCol = true;
            this.FlexStkDet.FixedCols = 0;
            this.FlexStkDet.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlexStkDet.GridColor = System.Drawing.Color.Silver;
            this.FlexStkDet.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlexStkDet.Location = new System.Drawing.Point(3, 18);
            this.FlexStkDet.Name = "FlexStkDet";
            this.FlexStkDet.NodeClosedPicture = null;
            this.FlexStkDet.NodeOpenPicture = null;
            this.FlexStkDet.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.FlexStkDet.OutlineCol = -1;
            this.FlexStkDet.RowHeightMin = 22;
            this.FlexStkDet.Rows = 1;
            this.FlexStkDet.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlexStkDet.ShowCellLabels = true;
            this.FlexStkDet.Size = new System.Drawing.Size(1226, 451);
            this.FlexStkDet.StyleInfo = resources.GetString("FlexStkDet.StyleInfo");
            this.FlexStkDet.TabIndex = 5;
            this.FlexStkDet.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.FlexStkDet.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // frmConsolidatedARDStock
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1232, 539);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.grpOpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmConsolidatedARDStock";
            this.Text = "Consolidated ARD Stock";
            this.grpOpt.ResumeLayout(false);
            this.grpOpt.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexStkDet)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox grpOpt;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DateTimePicker DtpToDate;
        private System.Windows.Forms.Label LblStatusDate;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexStkDet;
    }
}