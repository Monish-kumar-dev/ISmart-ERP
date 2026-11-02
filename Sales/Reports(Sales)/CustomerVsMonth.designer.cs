namespace  SWOT_MFG

{
    partial class CustomerVsMonth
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(CustomerVsMonth));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.LblSchMon = new System.Windows.Forms.Label();
            this.LblSchYear = new System.Windows.Forms.Label();
            this.TxtSchYear = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GrdCustVsMon = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this._flex = new SWOT_MFG.C1FlexDataTree();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustVsMon)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(952, 39);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 7;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1038, 40);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(444, 11);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 375;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(228, 6);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(204, 21);
            this.TxtLocationName.TabIndex = 372;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(139, 6);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(89, 21);
            this.TxtLocationCode.TabIndex = 371;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(44, 10);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 373;
            this.LblLoc.Text = "Location Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(434, 8);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 374;
            this.label4.Text = "*";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(549, 13);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(98, 15);
            this.LblCustCode.TabIndex = 378;
            this.LblCustCode.Text = "Customer Code :";
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustName.Location = new System.Drawing.Point(732, 10);
            this.TxtCustName.MaxLength = 75;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustName.Size = new System.Drawing.Size(212, 21);
            this.TxtCustName.TabIndex = 376;
            this.TxtCustName.Tag = "";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.AcceptsReturn = true;
            this.TxtCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(652, 10);
            this.TxtCustCode.MaxLength = 25;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(80, 21);
            this.TxtCustCode.TabIndex = 377;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.txtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtCustCode_KeyPress);
            // 
            // LblSchMon
            // 
            this.LblSchMon.AutoSize = true;
            this.LblSchMon.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSchMon.Location = new System.Drawing.Point(34, 39);
            this.LblSchMon.Name = "LblSchMon";
            this.LblSchMon.Size = new System.Drawing.Size(103, 15);
            this.LblSchMon.TabIndex = 386;
            this.LblSchMon.Text = "Schedule Month :";
            this.LblSchMon.Visible = false;
            // 
            // LblSchYear
            // 
            this.LblSchYear.AutoSize = true;
            this.LblSchYear.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSchYear.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSchYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSchYear.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSchYear.Location = new System.Drawing.Point(554, 42);
            this.LblSchYear.Name = "LblSchYear";
            this.LblSchYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSchYear.Size = new System.Drawing.Size(93, 15);
            this.LblSchYear.TabIndex = 389;
            this.LblSchYear.Text = "Schedule Year :";
            // 
            // TxtSchYear
            // 
            this.TxtSchYear.AcceptsReturn = true;
            this.TxtSchYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSchYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSchYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSchYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSchYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSchYear.Location = new System.Drawing.Point(652, 42);
            this.TxtSchYear.MaxLength = 75;
            this.TxtSchYear.Name = "TxtSchYear";
            this.TxtSchYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSchYear.Size = new System.Drawing.Size(80, 21);
            this.TxtSchYear.TabIndex = 387;
            this.TxtSchYear.Tag = "";
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1124, 40);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 392;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(952, 8);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(121, 23);
            this.CmbPrint.TabIndex = 425;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1079, 9);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 426;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GrdCustVsMon
            // 
            this.GrdCustVsMon.BackColor = System.Drawing.Color.White;
            this.GrdCustVsMon.BackColorAlternate = System.Drawing.Color.White;
            this.GrdCustVsMon.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdCustVsMon.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdCustVsMon.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdCustVsMon.ColumnInfo = "10,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdCustVsMon.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdCustVsMon.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCustVsMon.ForeColor = System.Drawing.Color.Black;
            this.GrdCustVsMon.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdCustVsMon.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdCustVsMon.GridColor = System.Drawing.Color.Wheat;
            this.GrdCustVsMon.GridColorFixed = System.Drawing.Color.Black;
            this.GrdCustVsMon.Location = new System.Drawing.Point(12, 73);
            this.GrdCustVsMon.Name = "GrdCustVsMon";
            this.GrdCustVsMon.NodeClosedPicture = null;
            this.GrdCustVsMon.NodeOpenPicture = null;
            this.GrdCustVsMon.OutlineCol = -1;
            this.GrdCustVsMon.Size = new System.Drawing.Size(1259, 475);
            this.GrdCustVsMon.StyleInfo = resources.GetString("GrdCustVsMon.StyleInfo");
            this.GrdCustVsMon.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdCustVsMon.TabIndex = 428;
            this.GrdCustVsMon.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // _flex
            // 
            this._flex.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.Rows;
            this._flex.AllowEditing = false;
            this._flex.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this._flex.ColumnInfo = "10,1,0,0,0,130,Columns:0{Width:34;Style:\"ImageAlign:RightCenter;\";}\t";
            this._flex.DrawMode = C1.Win.C1FlexGrid.DrawModeEnum.OwnerDraw;
            this._flex.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._flex.HighLight = C1.Win.C1FlexGrid.HighLightEnum.WithFocus;
            this._flex.Location = new System.Drawing.Point(241, 242);
            this._flex.Name = "_flex";
            this._flex.Rows.DefaultSize = 26;
            this._flex.ShowCursor = true;
            this._flex.Size = new System.Drawing.Size(364, 105);
            this._flex.StyleInfo = resources.GetString("_flex.StyleInfo");
            this._flex.TabIndex = 427;
            this._flex.Visible = false;
            this._flex.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Black;
            // 
            // CmbMonth
            // 
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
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
            this.CmbMonth.Location = new System.Drawing.Point(138, 34);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(121, 23);
            this.CmbMonth.TabIndex = 429;
            // 
            // CustomerVsMonth
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1347, 560);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.GrdCustVsMon);
            this.Controls.Add(this._flex);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.LblSchYear);
            this.Controls.Add(this.TxtSchYear);
            this.Controls.Add(this.LblSchMon);
            this.Controls.Add(this.LblCustCode);
            this.Controls.Add(this.TxtCustName);
            this.Controls.Add(this.TxtCustCode);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "CustomerVsMonth";
            this.Text = "Customer Wise Monthly Sales";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.CustomerVsMonthRpt_FormClosing);
            this.Load += new System.EventHandler(this.CustomerVsMonthRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CustomerVsMonthRpt_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustVsMon)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtCustName;
        public System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label LblSchMon;
        public System.Windows.Forms.Label LblSchYear;
        public System.Windows.Forms.TextBox TxtSchYear;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnExport;
        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdCustVsMon;
        private System.Windows.Forms.ComboBox CmbMonth;

    }
}