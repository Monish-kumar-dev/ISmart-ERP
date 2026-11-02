namespace SWOT_MFG
{
    partial class FrmTableDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTableDetails));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblToDt = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDt = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.CmbModule = new System.Windows.Forms.ComboBox();
            this.LblModule = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridTableDetails = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridTableDetails)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblToDt);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblFromDt);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.CmbModule);
            this.groupBox1.Controls.Add(this.LblModule);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(656, 72);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(386, 10);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 30);
            this.BtnProcess.TabIndex = 6832;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(575, 10);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 30);
            this.BtnExport.TabIndex = 6831;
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
            this.BtnRefresh.Location = new System.Drawing.Point(481, 10);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 30);
            this.BtnRefresh.TabIndex = 6830;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(282, 38);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 6829;
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(239, 44);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(37, 13);
            this.LblToDt.TabIndex = 6828;
            this.LblToDt.Text = "ToDt :";
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(282, 10);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 6827;
            // 
            // LblFromDt
            // 
            this.LblFromDt.AutoSize = true;
            this.LblFromDt.Location = new System.Drawing.Point(229, 16);
            this.LblFromDt.Name = "LblFromDt";
            this.LblFromDt.Size = new System.Drawing.Size(47, 13);
            this.LblFromDt.TabIndex = 6826;
            this.LblFromDt.Text = "FromDt :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(23, 44);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(40, 13);
            this.label1.TabIndex = 6818;
            this.label1.Text = "Type  :";
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Master",
            "Transcation"});
            this.CmbType.Location = new System.Drawing.Point(69, 41);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 6817;
            // 
            // CmbModule
            // 
            this.CmbModule.FormattingEnabled = true;
            this.CmbModule.Items.AddRange(new object[] {
            "Marketing",
            "Purchase",
            "Maintaineance",
            "Stores",
            "Quality",
            "HR",
            "Production ",
            "Costing",
            "Accounts",
            "Project",
            "NPD",
            "User Profile",
            "Task"});
            this.CmbModule.Location = new System.Drawing.Point(69, 13);
            this.CmbModule.Name = "CmbModule";
            this.CmbModule.Size = new System.Drawing.Size(121, 21);
            this.CmbModule.TabIndex = 6816;
            // 
            // LblModule
            // 
            this.LblModule.AutoSize = true;
            this.LblModule.Location = new System.Drawing.Point(12, 16);
            this.LblModule.Name = "LblModule";
            this.LblModule.Size = new System.Drawing.Size(51, 13);
            this.LblModule.TabIndex = 6815;
            this.LblModule.Text = "Module  :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridTableDetails);
            this.groupBox2.Location = new System.Drawing.Point(0, 72);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(656, 393);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridTableDetails
            // 
            this.GridTableDetails.BackColor = System.Drawing.Color.White;
            this.GridTableDetails.BackColorAlternate = System.Drawing.Color.White;
            this.GridTableDetails.BackColorBkg = System.Drawing.Color.Ivory;
            this.GridTableDetails.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GridTableDetails.BackColorSel = System.Drawing.Color.Wheat;
            this.GridTableDetails.ColumnInfo = resources.GetString("GridTableDetails.ColumnInfo");
            this.GridTableDetails.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GridTableDetails.ForeColor = System.Drawing.Color.Black;
            this.GridTableDetails.ForeColorFixed = System.Drawing.Color.Black;
            this.GridTableDetails.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GridTableDetails.GridColor = System.Drawing.Color.Wheat;
            this.GridTableDetails.GridColorFixed = System.Drawing.Color.Black;
            this.GridTableDetails.Location = new System.Drawing.Point(6, 12);
            this.GridTableDetails.Name = "GridTableDetails";
            this.GridTableDetails.NodeClosedPicture = null;
            this.GridTableDetails.NodeOpenPicture = null;
            this.GridTableDetails.OutlineCol = -1;
            this.GridTableDetails.Size = new System.Drawing.Size(642, 371);
            this.GridTableDetails.StyleInfo = resources.GetString("GridTableDetails.StyleInfo");
            this.GridTableDetails.TabIndex = 456;
            this.GridTableDetails.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmTableDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(656, 471);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTableDetails";
            this.Text = "Table Details";
            this.Load += new System.EventHandler(this.FrmTableDetails_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridTableDetails)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox CmbModule;
        private System.Windows.Forms.Label LblModule;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFromDt;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridTableDetails;
    }
}