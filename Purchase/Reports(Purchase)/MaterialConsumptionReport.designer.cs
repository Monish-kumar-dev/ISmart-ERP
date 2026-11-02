namespace SWOT_MFG
{
    partial class MaterialConsumptionReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MaterialConsumptionReport));
            this.GrdPOFlx = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.RbDetailed = new System.Windows.Forms.RadioButton();
            this.RbSummary = new System.Windows.Forms.RadioButton();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.LblHp = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.label4 = new System.Windows.Forms.Label();
            this.CmpReportType = new System.Windows.Forms.ComboBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdPOFlx
            // 
            this.GrdPOFlx.BackColor = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorAlternate = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdPOFlx.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdPOFlx.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdPOFlx.Cols = 9;
            this.GrdPOFlx.ColumnInfo = "9,1,0,0,0,100,Columns:";
            this.GrdPOFlx.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPOFlx.ForeColor = System.Drawing.Color.Black;
            this.GrdPOFlx.ForeColorFixed = System.Drawing.Color.White;
            this.GrdPOFlx.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdPOFlx.GridColor = System.Drawing.Color.Wheat;
            this.GrdPOFlx.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.Location = new System.Drawing.Point(12, 87);
            this.GrdPOFlx.Name = "GrdPOFlx";
            this.GrdPOFlx.NodeClosedPicture = null;
            this.GrdPOFlx.NodeOpenPicture = null;
            this.GrdPOFlx.OutlineCol = -1;
            this.GrdPOFlx.Rows = 2;
            this.GrdPOFlx.Size = new System.Drawing.Size(1106, 365);
            this.GrdPOFlx.StyleInfo = resources.GetString("GrdPOFlx.StyleInfo");
            this.GrdPOFlx.TabIndex = 223;
            this.GrdPOFlx.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(41, 38);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(43, 13);
            this.label2.TabIndex = 226;
            this.label2.Text = "Month :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(94, 35);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(76, 21);
            this.CmbMonth.TabIndex = 227;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(235, 39);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(35, 13);
            this.label3.TabIndex = 229;
            this.label3.Text = "Year :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.Color.White;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Location = new System.Drawing.Point(276, 35);
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(67, 20);
            this.TxtYear.TabIndex = 230;
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            // 
            // RbDetailed
            // 
            this.RbDetailed.AutoSize = true;
            this.RbDetailed.Location = new System.Drawing.Point(987, 31);
            this.RbDetailed.Name = "RbDetailed";
            this.RbDetailed.Size = new System.Drawing.Size(64, 17);
            this.RbDetailed.TabIndex = 231;
            this.RbDetailed.TabStop = true;
            this.RbDetailed.Text = "Detailed";
            this.RbDetailed.UseVisualStyleBackColor = true;
            this.RbDetailed.Visible = false;
            // 
            // RbSummary
            // 
            this.RbSummary.AutoSize = true;
            this.RbSummary.Location = new System.Drawing.Point(1057, 31);
            this.RbSummary.Name = "RbSummary";
            this.RbSummary.Size = new System.Drawing.Size(68, 17);
            this.RbSummary.TabIndex = 232;
            this.RbSummary.TabStop = true;
            this.RbSummary.Text = "Summary";
            this.RbSummary.UseVisualStyleBackColor = true;
            this.RbSummary.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(787, 25);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(4);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 27);
            this.BtnExport.TabIndex = 235;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.WhiteSmoke;
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(872, 25);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(4);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 27);
            this.BtnRefresh.TabIndex = 234;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(697, 25);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(85, 27);
            this.BtnProcess.TabIndex = 233;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(33, 9);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(60, 15);
            this.label24.TabIndex = 236;
            this.label24.Text = "Location :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(193, 9);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(150, 20);
            this.TxtLocationName.TabIndex = 240;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(96, 9);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(97, 20);
            this.TxtLocationCode.TabIndex = 239;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(351, 12);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 237;
            this.label6.Text = "*";
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(369, 12);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(105, 15);
            this.LblHp.TabIndex = 238;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "RM",
            "Others"});
            this.CmbType.Location = new System.Drawing.Point(547, 12);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(129, 21);
            this.CmbType.TabIndex = 241;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(481, 14);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(61, 15);
            this.label1.TabIndex = 242;
            this.label1.Text = "Category :";
            // 
            // progressBar1
            // 
            this.progressBar1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.progressBar1.ForeColor = System.Drawing.Color.Red;
            this.progressBar1.Location = new System.Drawing.Point(713, 58);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(212, 23);
            this.progressBar1.TabIndex = 445;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(463, 41);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(79, 15);
            this.label4.TabIndex = 447;
            this.label4.Text = "Report Type :";
            // 
            // CmpReportType
            // 
            this.CmpReportType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmpReportType.FormattingEnabled = true;
            this.CmpReportType.Items.AddRange(new object[] {
            "Invoice Based"});
            this.CmpReportType.Location = new System.Drawing.Point(547, 39);
            this.CmpReportType.Name = "CmpReportType";
            this.CmpReportType.Size = new System.Drawing.Size(129, 21);
            this.CmpReportType.TabIndex = 446;
            this.CmpReportType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmpReportType_KeyPress);
            // 
            // MaterialConsumptionReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1130, 464);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.CmpReportType);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.LblHp);
            this.Controls.Add(this.label24);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.RbSummary);
            this.Controls.Add(this.RbDetailed);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.GrdPOFlx);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "MaterialConsumptionReport";
            this.Text = "Material Consumption ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.RawMaterialStdPlanningReport_FormClosing);
            this.Load += new System.EventHandler(this.RawMaterialStdPlanningReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPOFlx;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.RadioButton RbDetailed;
        private System.Windows.Forms.RadioButton RbSummary;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        public System.Windows.Forms.Label label24;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.ComboBox CmbType;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.ProgressBar progressBar1;
        public System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmpReportType;
    }
}