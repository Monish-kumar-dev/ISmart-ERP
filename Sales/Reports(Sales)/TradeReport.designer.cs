namespace SWOT_MFG
{
    partial class TradeReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(TradeReport));
            this.CmbExport = new System.Windows.Forms.ComboBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.state = new System.Windows.Forms.ComboBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListCat = new System.Windows.Forms.CheckedListBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.GridTrade = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.ChkCat = new System.Windows.Forms.CheckBox();
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // CmbExport
            // 
            this.CmbExport.BackColor = System.Drawing.SystemColors.Window;
            this.CmbExport.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbExport.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbExport.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbExport.Items.AddRange(new object[] {
            "Excel"});
            this.CmbExport.Location = new System.Drawing.Point(649, 40);
            this.CmbExport.Margin = new System.Windows.Forms.Padding(4);
            this.CmbExport.Name = "CmbExport";
            this.CmbExport.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbExport.Size = new System.Drawing.Size(101, 23);
            this.CmbExport.TabIndex = 250;
            this.CmbExport.Tag = "";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(779, 36);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 251;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(867, 36);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 252;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(955, 36);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 253;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(1043, 36);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
            this.BtnPrint.TabIndex = 254;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // state
            // 
            this.state.BackColor = System.Drawing.SystemColors.Window;
            this.state.Cursor = System.Windows.Forms.Cursors.Default;
            this.state.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.state.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.state.ForeColor = System.Drawing.SystemColors.WindowText;
            this.state.Items.AddRange(new object[] {
            "Excel"});
            this.state.Location = new System.Drawing.Point(94, 17);
            this.state.Margin = new System.Windows.Forms.Padding(4);
            this.state.Name = "state";
            this.state.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.state.Size = new System.Drawing.Size(166, 23);
            this.state.TabIndex = 255;
            this.state.Tag = "";
            this.state.SelectedIndexChanged += new System.EventHandler(this.state_SelectedIndexChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(39, 19);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(41, 14);
            this.LblEntryNo.TabIndex = 256;
            this.LblEntryNo.Text = "State :";
            // 
            // ChkListCat
            // 
            this.ChkListCat.FormattingEnabled = true;
            this.ChkListCat.Location = new System.Drawing.Point(449, 17);
            this.ChkListCat.Name = "ChkListCat";
            this.ChkListCat.Size = new System.Drawing.Size(193, 79);
            this.ChkListCat.TabIndex = 257;
            this.ChkListCat.ItemCheck += new System.Windows.Forms.ItemCheckEventHandler(this.ChkListCat_ItemCheck);
            this.ChkListCat.Leave += new System.EventHandler(this.ChkListCat_Leave);
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(362, 53);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 26);
            this.DTP2.TabIndex = 263;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(189, 53);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 26);
            this.DTP1.TabIndex = 261;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(273, 53);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(89, 22);
            this.TxtToDate.TabIndex = 262;
            this.TxtToDate.Tag = "D To date";
            this.TxtToDate.Enter += new System.EventHandler(this.TxtToDate_Enter);
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Leave += new System.EventHandler(this.TxtToDate_Leave);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(106, 53);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(83, 22);
            this.TxtFromDate.TabIndex = 260;
            this.TxtFromDate.Tag = "D From Date";
            this.TxtFromDate.Enter += new System.EventHandler(this.TxtFromDate_Enter);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Leave += new System.EventHandler(this.TxtFromDate_Leave);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.Location = new System.Drawing.Point(213, 55);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(54, 14);
            this.LblToDate.TabIndex = 259;
            this.LblToDate.Text = "To Date :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(30, 55);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(69, 14);
            this.LblFromDate.TabIndex = 258;
            this.LblFromDate.Text = "From Date :";
            // 
            // GridTrade
            // 
            this.GridTrade.BackColor = System.Drawing.Color.White;
            this.GridTrade.BackColorAlternate = System.Drawing.Color.White;
            this.GridTrade.BackColorBkg = System.Drawing.Color.Ivory;
            this.GridTrade.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GridTrade.BackColorSel = System.Drawing.Color.Wheat;
            this.GridTrade.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridTrade.Cols = 50;
            this.GridTrade.ColumnInfo = "50,1,0,0,0,100,Columns:";
            this.GridTrade.Font = new System.Drawing.Font("Arial", 9F);
            this.GridTrade.ForeColor = System.Drawing.Color.Black;
            this.GridTrade.ForeColorFixed = System.Drawing.Color.Black;
            this.GridTrade.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GridTrade.GridColor = System.Drawing.Color.Wheat;
            this.GridTrade.GridColorFixed = System.Drawing.Color.Black;
            this.GridTrade.Location = new System.Drawing.Point(12, 114);
            this.GridTrade.Name = "GridTrade";
            this.GridTrade.NodeClosedPicture = null;
            this.GridTrade.NodeOpenPicture = null;
            this.GridTrade.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GridTrade.OutlineCol = -1;
            this.GridTrade.Rows = 1;
            this.GridTrade.Size = new System.Drawing.Size(1143, 420);
            this.GridTrade.StyleInfo = resources.GetString("GridTrade.StyleInfo");
            this.GridTrade.TabIndex = 264;
            this.GridTrade.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GridTrade.TreeColor = System.Drawing.Color.DarkGray;
            this.GridTrade.Click += new System.EventHandler(this.GridTrade_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.ChkCat);
            this.groupBox1.Controls.Add(this.state);
            this.groupBox1.Controls.Add(this.LblEntryNo);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.ChkListCat);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.CmbExport);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Location = new System.Drawing.Point(12, 4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1143, 104);
            this.groupBox1.TabIndex = 265;
            this.groupBox1.TabStop = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label5.Location = new System.Drawing.Point(80, 20);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 266;
            this.label5.Text = "*";
            // 
            // ChkCat
            // 
            this.ChkCat.AutoSize = true;
            this.ChkCat.Location = new System.Drawing.Point(396, 53);
            this.ChkCat.Name = "ChkCat";
            this.ChkCat.Size = new System.Drawing.Size(37, 17);
            this.ChkCat.TabIndex = 264;
            this.ChkCat.Text = "All";
            this.ChkCat.UseVisualStyleBackColor = true;
            this.ChkCat.CheckedChanged += new System.EventHandler(this.ChkCat_CheckedChanged);
            // 
            // TradeReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1169, 541);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.GridTrade);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Name = "TradeReport";
            this.Text = "TradeReport";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.TradeReport_FormClosing);
            this.Load += new System.EventHandler(this.TradeReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.ComboBox CmbExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.ComboBox state;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCat;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridTrade;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.CheckBox ChkCat;
        private System.Windows.Forms.Label label5;
    }
}