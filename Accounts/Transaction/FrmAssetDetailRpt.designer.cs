namespace SWOT_MFG
{
    partial class FrmAssetDetailRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAssetDetailRpt));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.LblHp5 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSGroupHeadName = new System.Windows.Forms.TextBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrdSuppPay = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.groupBox1.SuspendLayout();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSuppPay)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(864, 23);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 28);
            this.BtnProcess.TabIndex = 2;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.LblHp5);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtSGroupHeadName);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(5, 5);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1256, 68);
            this.groupBox1.TabIndex = 286;
            this.groupBox1.TabStop = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1146, 22);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(88, 28);
            this.button1.TabIndex = 252;
            this.button1.Text = "&Print";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // LblHp5
            // 
            this.LblHp5.AutoSize = true;
            this.LblHp5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp5.ForeColor = System.Drawing.Color.Blue;
            this.LblHp5.Location = new System.Drawing.Point(478, 32);
            this.LblHp5.Name = "LblHp5";
            this.LblHp5.Size = new System.Drawing.Size(105, 15);
            this.LblHp5.TabIndex = 251;
            this.LblHp5.Text = "Press F1 For Help";
            this.LblHp5.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(75, 30);
            this.label1.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(117, 15);
            this.label1.TabIndex = 92;
            this.label1.Text = "Group Head Name :";
            // 
            // TxtSGroupHeadName
            // 
            this.TxtSGroupHeadName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSGroupHeadName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSGroupHeadName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSGroupHeadName.Location = new System.Drawing.Point(199, 29);
            this.TxtSGroupHeadName.Margin = new System.Windows.Forms.Padding(2);
            this.TxtSGroupHeadName.MaxLength = 100;
            this.TxtSGroupHeadName.Name = "TxtSGroupHeadName";
            this.TxtSGroupHeadName.ReadOnly = true;
            this.TxtSGroupHeadName.Size = new System.Drawing.Size(274, 21);
            this.TxtSGroupHeadName.TabIndex = 91;
            this.TxtSGroupHeadName.Tag = "";
            this.TxtSGroupHeadName.DoubleClick += new System.EventHandler(this.TxtSGroupHeadName_DoubleClick);
            this.TxtSGroupHeadName.Enter += new System.EventHandler(this.TxtSGroupHeadName_Enter);
            this.TxtSGroupHeadName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSGroupHeadName_KeyDown);
            this.TxtSGroupHeadName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSGroupHeadName_KeyPress);
            this.TxtSGroupHeadName.Leave += new System.EventHandler(this.TxtSGroupHeadName_Leave);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1052, 22);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(88, 28);
            this.BtnExport.TabIndex = 90;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(958, 23);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 28);
            this.BtnRefresh.TabIndex = 89;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrdSuppPay);
            this.GrpReport.Location = new System.Drawing.Point(8, 76);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1253, 483);
            this.GrpReport.TabIndex = 287;
            this.GrpReport.TabStop = false;
            // 
            // GrdSuppPay
            // 
            this.GrdSuppPay.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdSuppPay.BackColorFixed = System.Drawing.Color.Lavender;
            this.GrdSuppPay.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdSuppPay.ColumnInfo = resources.GetString("GrdSuppPay.ColumnInfo");
            this.GrdSuppPay.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSuppPay.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdSuppPay.FixedCols = 0;
            this.GrdSuppPay.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdSuppPay.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdSuppPay.Location = new System.Drawing.Point(4, 18);
            this.GrdSuppPay.Name = "GrdSuppPay";
            this.GrdSuppPay.NodeClosedPicture = null;
            this.GrdSuppPay.NodeOpenPicture = null;
            this.GrdSuppPay.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdSuppPay.OutlineCol = -1;
            this.GrdSuppPay.Rows = 1;
            this.GrdSuppPay.Size = new System.Drawing.Size(1245, 461);
            this.GrdSuppPay.StyleInfo = resources.GetString("GrdSuppPay.StyleInfo");
            this.GrdSuppPay.TabIndex = 0;
            this.GrdSuppPay.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdSuppPay.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Voucher No";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmAssetDetailRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1267, 574);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAssetDetailRpt";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Assert ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCashPayments_FormClosing);
            this.Load += new System.EventHandler(this.FrmCashPayments_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCashPayments_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.GrpReport.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSuppPay)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSGroupHeadName;
        private System.Windows.Forms.GroupBox GrpReport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSuppPay;
        private System.Windows.Forms.Label LblHp5;
        private System.Windows.Forms.Button button1;
    }
}