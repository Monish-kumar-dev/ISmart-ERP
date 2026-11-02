namespace SWOT_MFG
{
    partial class FrmPOAlternatemapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPOAlternatemapping));
            this.txtMouldName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtMould = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtWoNo = new System.Windows.Forms.TextBox();
            this.GrdToolPrdSumm = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.panel2 = new System.Windows.Forms.Panel();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdToolPrdSumm)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.panel1.SuspendLayout();
            this.panel2.SuspendLayout();
            this.SuspendLayout();
            // 
            // txtMouldName
            // 
            this.txtMouldName.BackColor = System.Drawing.Color.White;
            this.txtMouldName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMouldName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtMouldName.Location = new System.Drawing.Point(804, 170);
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
            this.TxtMould.Location = new System.Drawing.Point(695, 170);
            this.TxtMould.Name = "TxtMould";
            this.TxtMould.ReadOnly = true;
            this.TxtMould.Size = new System.Drawing.Size(113, 23);
            this.TxtMould.TabIndex = 108;
            this.TxtMould.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(24, 21);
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
            this.TxtWoNo.Location = new System.Drawing.Point(123, 19);
            this.TxtWoNo.Name = "TxtWoNo";
            this.TxtWoNo.Size = new System.Drawing.Size(277, 23);
            this.TxtWoNo.TabIndex = 100;
            this.TxtWoNo.Tag = "";
            this.TxtWoNo.DoubleClick += new System.EventHandler(this.TxtWoNo_DoubleClick);
            this.TxtWoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWoNo_KeyPress);
            // 
            // GrdToolPrdSumm
            // 
            this.GrdToolPrdSumm.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdToolPrdSumm.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.GrdToolPrdSumm.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdToolPrdSumm.Cols = 1;
            this.GrdToolPrdSumm.ColumnInfo = resources.GetString("GrdToolPrdSumm.ColumnInfo");
            this.GrdToolPrdSumm.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdToolPrdSumm.FixedCols = 0;
            this.GrdToolPrdSumm.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdToolPrdSumm.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdToolPrdSumm.Location = new System.Drawing.Point(0, 0);
            this.GrdToolPrdSumm.Name = "GrdToolPrdSumm";
            this.GrdToolPrdSumm.NodeClosedPicture = null;
            this.GrdToolPrdSumm.NodeOpenPicture = null;
            this.GrdToolPrdSumm.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdToolPrdSumm.OutlineCol = 0;
            this.GrdToolPrdSumm.Rows = 1;
            this.GrdToolPrdSumm.Size = new System.Drawing.Size(817, 330);
            this.GrdToolPrdSumm.StyleInfo = resources.GetString("GrdToolPrdSumm.StyleInfo");
            this.GrdToolPrdSumm.TabIndex = 114;
            this.GrdToolPrdSumm.Tree.Column = 0;
            this.GrdToolPrdSumm.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdToolPrdSumm.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdToolPrdSumm.DoubleClick += new System.EventHandler(this.GrdToolPrdSumm_DoubleClick);
            this.GrdToolPrdSumm.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdToolPrdSumm_KeyDown);
            this.GrdToolPrdSumm.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdToolPrdSumm_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(625, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 113;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click_1);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(544, 19);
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
            this.BtnProcess.Location = new System.Drawing.Point(463, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 111;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.BtnProcess);
            this.groupBox2.Controls.Add(this.BtnRefresh);
            this.groupBox2.Controls.Add(this.BtnExport);
            this.groupBox2.Controls.Add(this.TxtWoNo);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(817, 66);
            this.groupBox2.TabIndex = 116;
            this.groupBox2.TabStop = false;
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.GrdToolPrdSumm);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel1.Location = new System.Drawing.Point(0, 66);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(817, 330);
            this.panel1.TabIndex = 117;
            // 
            // panel2
            // 
            this.panel2.Controls.Add(this.BtnCancel);
            this.panel2.Controls.Add(this.BtnSubmit);
            this.panel2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.panel2.Location = new System.Drawing.Point(0, 335);
            this.panel2.Name = "panel2";
            this.panel2.Size = new System.Drawing.Size(817, 61);
            this.panel2.TabIndex = 118;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(330, 19);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 112;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(411, 19);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 113;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // FrmPOAlternatemapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(817, 396);
            this.Controls.Add(this.panel2);
            this.Controls.Add(this.panel1);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.txtMouldName);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.TxtMould);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmPOAlternatemapping";
            this.Text = "PO Alternate Mapping";
            ((System.ComponentModel.ISupportInitialize)(this.GrdToolPrdSumm)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.panel1.ResumeLayout(false);
            this.panel2.ResumeLayout(false);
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
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Panel panel2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
    }
}