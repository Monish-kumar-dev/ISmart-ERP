namespace SWOT_MFG
{
    partial class SC_IncomingGST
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SC_IncomingGST));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrm = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdIn = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdIn)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.BtnPrnt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.LblFrm);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtGrnNo);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1179, 63);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(97, 26);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(45, 13);
            this.label2.TabIndex = 19;
            this.label2.Text = "DC No :";
            this.label2.Visible = false;
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrnt.Location = new System.Drawing.Point(1053, 24);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(75, 23);
            this.BtnPrnt.TabIndex = 18;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = true;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(967, 24);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 17;
            this.BtnExport.Text = "&Export To ";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Location = new System.Drawing.Point(881, 24);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 16;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(793, 24);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 15;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(94, 26);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(50, 13);
            this.label1.TabIndex = 9;
            this.label1.Text = "Grn No  :";
            this.label1.Visible = false;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Location = new System.Drawing.Point(527, 25);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(55, 13);
            this.LblTo.TabIndex = 8;
            this.LblTo.Text = "To Date  :";
            // 
            // LblFrm
            // 
            this.LblFrm.AutoSize = true;
            this.LblFrm.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblFrm.Location = new System.Drawing.Point(345, 26);
            this.LblFrm.Name = "LblFrm";
            this.LblFrm.Size = new System.Drawing.Size(62, 13);
            this.LblFrm.TabIndex = 7;
            this.LblFrm.Text = "From Date :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(665, 23);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 6;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(498, 24);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 5;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Location = new System.Drawing.Point(149, 23);
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.Size = new System.Drawing.Size(142, 20);
            this.TxtGrnNo.TabIndex = 2;
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(586, 23);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(96, 20);
            this.TxtTo.TabIndex = 1;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(411, 24);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(105, 20);
            this.TxtFrom.TabIndex = 0;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdIn);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 63);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1179, 445);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdIn
            // 
            this.FlxGrdIn.AllowFiltering = true;
            this.FlxGrdIn.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.FlxGrdIn.BackColorBkg = System.Drawing.SystemColors.Window;
            this.FlxGrdIn.BackColorFixed = System.Drawing.Color.LightSteelBlue;
            this.FlxGrdIn.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdIn.Cols = 1;
            this.FlxGrdIn.ColumnInfo = "1,0,0,0,0,95,Columns:0{AllowSorting:False;}\t";
            this.FlxGrdIn.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdIn.ExtendLastCol = true;
            this.FlxGrdIn.FixedCols = 0;
            this.FlxGrdIn.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxGrdIn.GridColor = System.Drawing.Color.Silver;
            this.FlxGrdIn.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxGrdIn.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdIn.Name = "FlxGrdIn";
            this.FlxGrdIn.NodeClosedPicture = null;
            this.FlxGrdIn.NodeOpenPicture = null;
            this.FlxGrdIn.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlxGrdIn.OutlineCol = -1;
            this.FlxGrdIn.RowHeightMin = 23;
            this.FlxGrdIn.Rows = 1;
            this.FlxGrdIn.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlxGrdIn.ShowCellLabels = true;
            this.FlxGrdIn.Size = new System.Drawing.Size(1173, 426);
            this.FlxGrdIn.StyleInfo = resources.GetString("FlxGrdIn.StyleInfo");
            this.FlxGrdIn.TabIndex = 431;
            this.FlxGrdIn.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlxGrdIn.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // SC_IncomingGST
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1179, 508);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "SC_IncomingGST";
            this.Text = "SC Incoming GST";
            this.Load += new System.EventHandler(this.SC_IncomingGST_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdIn)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrm;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdIn;
        private System.Windows.Forms.Label label2;
    }
}