namespace  SWOT_MFG

{
    partial class FoodDeductionRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FoodDeductionRpt));
            this.GrdInv = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.LblMonth = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.button3 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRef = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdInv
            // 
            this.GrdInv.BackColor = System.Drawing.Color.White;
            this.GrdInv.BackColorAlternate = System.Drawing.Color.White;
            this.GrdInv.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdInv.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdInv.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdInv.ColumnInfo = "10,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdInv.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdInv.GridColor = System.Drawing.Color.Wheat;
            this.GrdInv.GridColorFixed = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(12, 66);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(944, 395);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdInv.TabIndex = 428;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(355, 17);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 430;
            this.LblMonth.Text = "Month :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December"});
            this.CmbMonth.Location = new System.Drawing.Point(409, 17);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 23);
            this.CmbMonth.TabIndex = 429;
            this.CmbMonth.Tag = "S Month";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(593, 17);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 21);
            this.TxtYear.TabIndex = 431;
            this.TxtYear.Tag = "N Year";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(552, 17);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 432;
            this.LblYear.Text = "Year :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(162, 17);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(172, 21);
            this.TxtLocationName.TabIndex = 434;
            this.TxtLocationName.Tag = "S Location Name";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(89, 17);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 433;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(25, 17);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 435;
            this.LblLocation.Text = "Location :";
            // 
            // button3
            // 
            this.button3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button3.BackgroundImage")));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.White;
            this.button3.Location = new System.Drawing.Point(791, 17);
            this.button3.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(74, 30);
            this.button3.TabIndex = 437;
            this.button3.Text = "&Export Excel";
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(717, 17);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(74, 30);
            this.BtnProcess.TabIndex = 436;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // BtnRef
            // 
            this.BtnRef.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRef.BackgroundImage")));
            this.BtnRef.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRef.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRef.ForeColor = System.Drawing.Color.White;
            this.BtnRef.Location = new System.Drawing.Point(868, 17);
            this.BtnRef.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRef.Name = "BtnRef";
            this.BtnRef.Size = new System.Drawing.Size(74, 30);
            this.BtnRef.TabIndex = 438;
            this.BtnRef.Text = "&Refresh";
            this.BtnRef.UseVisualStyleBackColor = true;
            this.BtnRef.Click += new System.EventHandler(this.BtnRef_Click);
            // 
            // FoodDeductionRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(954, 560);
            this.Controls.Add(this.BtnRef);
            this.Controls.Add(this.button3);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLocation);
            this.Controls.Add(this.TxtYear);
            this.Controls.Add(this.LblYear);
            this.Controls.Add(this.LblMonth);
            this.Controls.Add(this.CmbMonth);
            this.Controls.Add(this.GrdInv);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FoodDeductionRpt";
            this.Tag = "Food Deduction Rpt";
            this.Text = "Food Deduction Rpt";
            this.Load += new System.EventHandler(this.FoodDeductionRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdInv;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblYear;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRef;

    }
}