namespace SWOT_MFG
{
    partial class FrmOperationStageWiseReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOperationStageWiseReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblHp = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label24 = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.HlpJb = new System.Windows.Forms.Label();
            this.TxtJobcardNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.C1FlexStage = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.C1FlexStage)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblHp);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.label24);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.HlpJb);
            this.groupBox1.Controls.Add(this.TxtJobcardNo);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(966, 76);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(375, 46);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(55, 15);
            this.LblHp.TabIndex = 124151;
            this.LblHp.Text = "Press F1";
            this.LblHp.Visible = false;
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.Color.LightGray;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Enabled = false;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(166, 46);
            this.TxtItemName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtItemName.MaxLength = 100;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(191, 21);
            this.TxtItemName.TabIndex = 124149;
            this.TxtItemName.Tag = "S Supplier Name";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(81, 46);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtItemCode.MaxLength = 100;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(86, 21);
            this.TxtItemCode.TabIndex = 124147;
            this.TxtItemCode.TabStop = false;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(9, 49);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(69, 15);
            this.label24.TabIndex = 124148;
            this.label24.Text = "Item Code :";
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(748, 18);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 34);
            this.BtnExport.TabIndex = 124146;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(830, 18);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 34);
            this.BtnRefresh.TabIndex = 124145;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(670, 18);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(76, 34);
            this.BtnProcess.TabIndex = 124144;
            this.BtnProcess.Text = "Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // HlpJb
            // 
            this.HlpJb.AutoSize = true;
            this.HlpJb.ForeColor = System.Drawing.Color.Blue;
            this.HlpJb.Location = new System.Drawing.Point(375, 25);
            this.HlpJb.Name = "HlpJb";
            this.HlpJb.Size = new System.Drawing.Size(48, 13);
            this.HlpJb.TabIndex = 2;
            this.HlpJb.Text = "Press F1";
            this.HlpJb.Visible = false;
            // 
            // TxtJobcardNo
            // 
            this.TxtJobcardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobcardNo.Location = new System.Drawing.Point(81, 22);
            this.TxtJobcardNo.Name = "TxtJobcardNo";
            this.TxtJobcardNo.Size = new System.Drawing.Size(276, 20);
            this.TxtJobcardNo.TabIndex = 1;
            this.TxtJobcardNo.DockChanged += new System.EventHandler(this.TxtJobcardNo_DockChanged);
            this.TxtJobcardNo.DoubleClick += new System.EventHandler(this.TxtJobcardNo_DoubleClick);
            this.TxtJobcardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobcardNo_KeyDown);
            this.TxtJobcardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobcardNo_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(12, 24);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(66, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "JobCardNo :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.C1FlexStage);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 76);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(966, 483);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // C1FlexStage
            // 
            this.C1FlexStage.ColumnInfo = "10,1,0,0,0,95,Columns:7{Style:\"Format:\"\"N4\"\";DataType:System.Double;TextAlign:Gen" +
    "eralCenter;\";}\t";
            this.C1FlexStage.Dock = System.Windows.Forms.DockStyle.Fill;
            this.C1FlexStage.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.C1FlexStage.Location = new System.Drawing.Point(3, 16);
            this.C1FlexStage.Name = "C1FlexStage";
            this.C1FlexStage.NodeClosedPicture = null;
            this.C1FlexStage.NodeOpenPicture = null;
            this.C1FlexStage.OutlineCol = -1;
            this.C1FlexStage.Size = new System.Drawing.Size(960, 464);
            this.C1FlexStage.TabIndex = 0;
            this.C1FlexStage.TreeColor = System.Drawing.Color.DarkGray;
            this.C1FlexStage.Click += new System.EventHandler(this.C1FlexStage_Click);
            // 
            // FrmOperationStageWiseReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(966, 559);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOperationStageWiseReport";
            this.Tag = "Operator Wise Production Report";
            this.Text = "Operation Stage Wise Report";
            this.Load += new System.EventHandler(this.FrmOperationStageWiseReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.C1FlexStage)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic C1FlexStage;
        private System.Windows.Forms.Label HlpJb;
        private System.Windows.Forms.TextBox TxtJobcardNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblHp;
        public System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label label24;
    }
}