namespace SWOT_MFG
{
    partial class ItemMasterTempReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ItemMasterTempReport));
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.TxtStatus = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPartID = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.c1FlexGridClassic1 = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.GrpOptions.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.TxtStatus);
            this.GrpOptions.Controls.Add(this.label1);
            this.GrpOptions.Controls.Add(this.label2);
            this.GrpOptions.Controls.Add(this.label3);
            this.GrpOptions.Controls.Add(this.TxtPartID);
            this.GrpOptions.Controls.Add(this.label7);
            this.GrpOptions.Controls.Add(this.label8);
            this.GrpOptions.Controls.Add(this.label5);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1088, 80);
            this.GrpOptions.TabIndex = 1;
            this.GrpOptions.TabStop = false;
            // 
            // TxtStatus
            // 
            this.TxtStatus.AcceptsReturn = true;
            this.TxtStatus.BackColor = System.Drawing.SystemColors.Window;
            this.TxtStatus.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStatus.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtStatus.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStatus.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtStatus.Location = new System.Drawing.Point(617, 33);
            this.TxtStatus.MaxLength = 25;
            this.TxtStatus.Name = "TxtStatus";
            this.TxtStatus.ReadOnly = true;
            this.TxtStatus.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtStatus.Size = new System.Drawing.Size(116, 21);
            this.TxtStatus.TabIndex = 470;
            this.TxtStatus.Tag = "ItemMaster Template Report";
            this.TxtStatus.DoubleClick += new System.EventHandler(this.TxtStatus_DoubleClick);
            this.TxtStatus.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtStatus_KeyDown);
            this.TxtStatus.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStatus_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(752, 37);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 15);
            this.label1.TabIndex = 469;
            this.label1.Text = "Press F1";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(741, 37);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 468;
            this.label2.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(558, 35);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(47, 15);
            this.label3.TabIndex = 467;
            this.label3.Text = "Status :";
            // 
            // TxtPartID
            // 
            this.TxtPartID.AcceptsReturn = true;
            this.TxtPartID.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartID.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartID.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartID.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartID.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartID.Location = new System.Drawing.Point(119, 30);
            this.TxtPartID.MaxLength = 25;
            this.TxtPartID.Name = "TxtPartID";
            this.TxtPartID.ReadOnly = true;
            this.TxtPartID.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartID.Size = new System.Drawing.Size(324, 21);
            this.TxtPartID.TabIndex = 466;
            this.TxtPartID.Tag = "ItemMaster Template Report";
            this.TxtPartID.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtPartID.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtPartID.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(460, 32);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(55, 15);
            this.label7.TabIndex = 455;
            this.label7.Text = "Press F1";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(449, 32);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(12, 15);
            this.label8.TabIndex = 454;
            this.label8.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(60, 32);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(54, 15);
            this.label5.TabIndex = 451;
            this.label5.Text = "Project  :";
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.btnRefresh.ForeColor = System.Drawing.Color.Black;
            this.btnRefresh.Location = new System.Drawing.Point(886, 49);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(88, 25);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(886, 20);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(86, 25);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnExcelExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExcelExport.Location = new System.Drawing.Point(977, 20);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(91, 25);
            this.BtnExcelExport.TabIndex = 129;
            this.BtnExcelExport.Text = "&Export";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this._btnPrint.ForeColor = System.Drawing.Color.Black;
            this._btnPrint.Location = new System.Drawing.Point(977, 49);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(91, 24);
            this._btnPrint.TabIndex = 128;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.c1FlexGridClassic1);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 80);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1088, 437);
            this.groupBox2.TabIndex = 3;
            this.groupBox2.TabStop = false;
            // 
            // c1FlexGridClassic1
            // 
            this.c1FlexGridClassic1.Cols = 0;
            this.c1FlexGridClassic1.ColumnInfo = "0,0,0,0,0,95,Columns:";
            this.c1FlexGridClassic1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.c1FlexGridClassic1.FixedCols = 0;
            this.c1FlexGridClassic1.FixedRows = 2;
            this.c1FlexGridClassic1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.c1FlexGridClassic1.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.c1FlexGridClassic1.Location = new System.Drawing.Point(3, 16);
            this.c1FlexGridClassic1.Name = "c1FlexGridClassic1";
            this.c1FlexGridClassic1.NodeClosedPicture = null;
            this.c1FlexGridClassic1.NodeOpenPicture = null;
            this.c1FlexGridClassic1.OutlineCol = -1;
            this.c1FlexGridClassic1.Size = new System.Drawing.Size(1082, 418);
            this.c1FlexGridClassic1.StyleInfo = resources.GetString("c1FlexGridClassic1.StyleInfo");
            this.c1FlexGridClassic1.TabIndex = 0;
            this.c1FlexGridClassic1.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // ItemMasterTempReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1088, 517);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.GrpOptions);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ItemMasterTempReport";
            this.Tag = "ItemMaster Template Report";
            this.Text = "Project Kick Off";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.InvoiceCostingReport_FormClosing);
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGridClassic1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic c1FlexGridClassic1;
        public System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.TextBox TxtPartID;
        public System.Windows.Forms.TextBox TxtStatus;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        public System.Windows.Forms.Label label3;
    }
}