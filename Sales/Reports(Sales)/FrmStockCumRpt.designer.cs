namespace SWOT_MFG
{
    partial class FrmStockCumRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmStockCumRpt));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.FlexStockReport = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.dtpStockDate = new System.Windows.Forms.DateTimePicker();
            this.lblStockDate = new System.Windows.Forms.Label();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexStockReport)).BeginInit();
            this.GrpOptions.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.FlexStockReport);
            this.GrpReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrpReport.Location = new System.Drawing.Point(0, 57);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(980, 435);
            this.GrpReport.TabIndex = 3;
            this.GrpReport.TabStop = false;
            // 
            // FlexStockReport
            // 
            this.FlexStockReport.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexStockReport.BackColorFixed = System.Drawing.Color.Lavender;
            this.FlexStockReport.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexStockReport.Cols = 1;
            this.FlexStockReport.ColumnInfo = "1,0,0,0,0,100,Columns:";
            this.FlexStockReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexStockReport.ExtendLastCol = true;
            this.FlexStockReport.FixedCols = 0;
            this.FlexStockReport.GridColor = System.Drawing.Color.Silver;
            this.FlexStockReport.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlexStockReport.Location = new System.Drawing.Point(4, 18);
            this.FlexStockReport.Name = "FlexStockReport";
            this.FlexStockReport.NodeClosedPicture = null;
            this.FlexStockReport.NodeOpenPicture = null;
            this.FlexStockReport.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlexStockReport.OutlineCol = -1;
            this.FlexStockReport.RowHeightMin = 20;
            this.FlexStockReport.Rows = 1;
            this.FlexStockReport.Size = new System.Drawing.Size(972, 413);
            this.FlexStockReport.StyleInfo = resources.GetString("FlexStockReport.StyleInfo");
            this.FlexStockReport.TabIndex = 4;
            this.FlexStockReport.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlexStockReport.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.button1);
            this.GrpOptions.Controls.Add(this.BtnShow);
            this.GrpOptions.Controls.Add(this.dtpStockDate);
            this.GrpOptions.Controls.Add(this.lblStockDate);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(980, 57);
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
            // FrmStockCumRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(980, 492);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmStockCumRpt";
            this.Text = "Cumulative Stock Report";
            this.Activated += new System.EventHandler(this.FrmStockCumRpt_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmStockCumRpt_FormClosing);
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.FrmStockCumRpt_FormClosed);
            this.Load += new System.EventHandler(this.FrmStockCumRpt_Load);
            this.GrpReport.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexStockReport)).EndInit();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexStockReport;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.DateTimePicker dtpStockDate;
        private System.Windows.Forms.Label lblStockDate;
    }
}