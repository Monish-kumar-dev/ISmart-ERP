namespace SWOT_MFG
{
    partial class FrmLeaveBalance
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLeaveBalance));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GridTrade = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(542, 22);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 10;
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
            this.BtnRefresh.Location = new System.Drawing.Point(621, 22);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 11;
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
            this.BtnExport.Location = new System.Drawing.Point(542, 57);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 12;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GridTrade
            // 
            this.GridTrade.BackColorFixed = System.Drawing.Color.LightSteelBlue;
            this.GridTrade.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridTrade.Cols = 50;
            this.GridTrade.ColumnInfo = "50,1,0,0,0,100,Columns:";
            this.GridTrade.Font = new System.Drawing.Font("Arial", 9F);
            this.GridTrade.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GridTrade.Location = new System.Drawing.Point(10, 112);
            this.GridTrade.Name = "GridTrade";
            this.GridTrade.NodeClosedPicture = null;
            this.GridTrade.NodeOpenPicture = null;
            this.GridTrade.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GridTrade.OutlineCol = -1;
            this.GridTrade.Rows = 1;
            this.GridTrade.Size = new System.Drawing.Size(1004, 436);
            this.GridTrade.StyleInfo = resources.GetString("GridTrade.StyleInfo");
            this.GridTrade.TabIndex = 264;
            this.GridTrade.TabStop = false;
            this.GridTrade.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar)
                        | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GridTrade.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.GridTrade);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(3, -2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1026, 553);
            this.groupBox1.TabIndex = 265;
            this.groupBox1.TabStop = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(623, 57);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
            this.BtnPrint.TabIndex = 13;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Summary",
            "Details"});
            this.CmbType.Location = new System.Drawing.Point(106, 28);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 265;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(64, 33);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(37, 13);
            this.label1.TabIndex = 266;
            this.label1.Text = "Type :";
            // 
            // FrmLeaveBalance
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1035, 554);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLeaveBalance";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Leave Balance";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.TurnOverReport_FormClosing);
            this.Load += new System.EventHandler(this.TradeReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GridTrade)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnExport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridTrade;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbType;
    }
}