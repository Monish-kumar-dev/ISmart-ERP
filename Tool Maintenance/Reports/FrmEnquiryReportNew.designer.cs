namespace SWOT_MFG
{
    partial class FrmEnquiryReportNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEnquiryReportNew));
            this.txtMouldName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtMould = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtWoNo = new System.Windows.Forms.TextBox();
            this.GrdToolPrdSumm = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdToolPrdSumm)).BeginInit();
            this.SuspendLayout();
            // 
            // txtMouldName
            // 
            this.txtMouldName.BackColor = System.Drawing.Color.White;
            this.txtMouldName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMouldName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMouldName.Location = new System.Drawing.Point(658, 182);
            this.txtMouldName.Name = "txtMouldName";
            this.txtMouldName.ReadOnly = true;
            this.txtMouldName.Size = new System.Drawing.Size(306, 23);
            this.txtMouldName.TabIndex = 110;
            this.txtMouldName.Tag = "";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(475, 184);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(67, 15);
            this.label6.TabIndex = 109;
            this.label6.Text = "Mould No :";
            // 
            // TxtMould
            // 
            this.TxtMould.BackColor = System.Drawing.Color.White;
            this.TxtMould.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMould.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMould.Location = new System.Drawing.Point(549, 182);
            this.TxtMould.Name = "TxtMould";
            this.TxtMould.ReadOnly = true;
            this.TxtMould.Size = new System.Drawing.Size(113, 23);
            this.TxtMould.TabIndex = 108;
            this.TxtMould.Tag = "";
            this.TxtMould.DoubleClick += new System.EventHandler(this.TxtMould_DoubleClick);
            this.TxtMould.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMould_KeyDown);
            this.TxtMould.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMould_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(81, 178);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(93, 15);
            this.label2.TabIndex = 101;
            this.label2.Text = "Internal WoNo :";
            // 
            // TxtWoNo
            // 
            this.TxtWoNo.BackColor = System.Drawing.Color.White;
            this.TxtWoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWoNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWoNo.Location = new System.Drawing.Point(181, 176);
            this.TxtWoNo.Name = "TxtWoNo";
            this.TxtWoNo.Size = new System.Drawing.Size(277, 23);
            this.TxtWoNo.TabIndex = 100;
            this.TxtWoNo.Tag = "";
            this.TxtWoNo.DoubleClick += new System.EventHandler(this.TxtWoNo_DoubleClick);
            this.TxtWoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWoNo_KeyDown);
            this.TxtWoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWoNo_KeyPress);
            this.TxtWoNo.KeyUp += new System.Windows.Forms.KeyEventHandler(this.TxtWoNo_KeyUp);
            // 
            // GrdToolPrdSumm
            // 
            this.GrdToolPrdSumm.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdToolPrdSumm.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.GrdToolPrdSumm.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdToolPrdSumm.Cols = 1;
            this.GrdToolPrdSumm.ColumnInfo = resources.GetString("GrdToolPrdSumm.ColumnInfo");
            this.GrdToolPrdSumm.FixedCols = 0;
            this.GrdToolPrdSumm.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdToolPrdSumm.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdToolPrdSumm.Location = new System.Drawing.Point(10, 50);
            this.GrdToolPrdSumm.Name = "GrdToolPrdSumm";
            this.GrdToolPrdSumm.NodeClosedPicture = null;
            this.GrdToolPrdSumm.NodeOpenPicture = null;
            this.GrdToolPrdSumm.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdToolPrdSumm.OutlineCol = 0;
            this.GrdToolPrdSumm.Rows = 1;
            this.GrdToolPrdSumm.Size = new System.Drawing.Size(1135, 519);
            this.GrdToolPrdSumm.StyleInfo = resources.GetString("GrdToolPrdSumm.StyleInfo");
            this.GrdToolPrdSumm.TabIndex = 114;
            this.GrdToolPrdSumm.Tree.Column = 0;
            this.GrdToolPrdSumm.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdToolPrdSumm.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(552, 13);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 113;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(471, 13);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 112;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(390, 11);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 111;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // textBox1
            // 
            this.textBox1.BackColor = System.Drawing.Color.Red;
            this.textBox1.Location = new System.Drawing.Point(670, 22);
            this.textBox1.Multiline = true;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(43, 15);
            this.textBox1.TabIndex = 115;
            // 
            // textBox2
            // 
            this.textBox2.BackColor = System.Drawing.Color.Orange;
            this.textBox2.Location = new System.Drawing.Point(903, 22);
            this.textBox2.Multiline = true;
            this.textBox2.Name = "textBox2";
            this.textBox2.Size = new System.Drawing.Size(43, 15);
            this.textBox2.TabIndex = 116;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Times New Roman", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Red;
            this.label1.Location = new System.Drawing.Point(716, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(170, 22);
            this.label1.TabIndex = 117;
            this.label1.Text = "Due Date Exceeded";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Times New Roman", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Orange;
            this.label3.Location = new System.Drawing.Point(947, 18);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(198, 22);
            this.label3.TabIndex = 118;
            this.label3.Text = "Customer Clarification";
            // 
            // FrmEnquiryReportNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1157, 576);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.textBox2);
            this.Controls.Add(this.textBox1);
            this.Controls.Add(this.GrdToolPrdSumm);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.txtMouldName);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.TxtMould);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtWoNo);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmEnquiryReportNew";
            this.Text = "Enquiry Aging";
            this.Load += new System.EventHandler(this.FrmToolFlowprocessReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdToolPrdSumm)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TextBox txtMouldName;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtMould;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtWoNo;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdToolPrdSumm;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label3;
    }
}