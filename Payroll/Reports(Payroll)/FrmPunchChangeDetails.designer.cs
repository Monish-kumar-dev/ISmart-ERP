namespace SWOT_MFG
{
    partial class FrmPunchChangeDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPunchChangeDetails));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.LblEffectiveDate = new System.Windows.Forms.Label();
            this.TxtEmployeeDate = new System.Windows.Forms.TextBox();
            this.LblS6 = new System.Windows.Forms.Label();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdEmployee = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.button1 = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmployee)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Controls.Add(this.DTP5);
            this.groupBox1.Controls.Add(this.LblEffectiveDate);
            this.groupBox1.Controls.Add(this.TxtEmployeeDate);
            this.groupBox1.Controls.Add(this.LblS6);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(5, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(797, 66);
            this.groupBox1.TabIndex = 2;
            this.groupBox1.TabStop = false;
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(209, 23);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 258;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // LblEffectiveDate
            // 
            this.LblEffectiveDate.AutoSize = true;
            this.LblEffectiveDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEffectiveDate.Location = new System.Drawing.Point(26, 26);
            this.LblEffectiveDate.Name = "LblEffectiveDate";
            this.LblEffectiveDate.Size = new System.Drawing.Size(39, 15);
            this.LblEffectiveDate.TabIndex = 261;
            this.LblEffectiveDate.Text = "Date :";
            // 
            // TxtEmployeeDate
            // 
            this.TxtEmployeeDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeDate.Location = new System.Drawing.Point(117, 23);
            this.TxtEmployeeDate.MaxLength = 10;
            this.TxtEmployeeDate.Name = "TxtEmployeeDate";
            this.TxtEmployeeDate.Size = new System.Drawing.Size(110, 21);
            this.TxtEmployeeDate.TabIndex = 257;
            this.TxtEmployeeDate.Tag = "D Date Of Birth";
            this.TxtEmployeeDate.Enter += new System.EventHandler(this.TxtEffectiveDate_Enter);
            this.TxtEmployeeDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEffectiveDate_KeyPress);
            this.TxtEmployeeDate.Leave += new System.EventHandler(this.TxtEffectiveDate_Leave);
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(180, 28);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(12, 15);
            this.LblS6.TabIndex = 260;
            this.LblS6.Text = "*";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(510, 21);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 256;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(426, 21);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 255;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdEmployee
            // 
            this.GrdEmployee.BackColor = System.Drawing.Color.White;
            this.GrdEmployee.BackColorAlternate = System.Drawing.Color.White;
            this.GrdEmployee.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdEmployee.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdEmployee.BackColorSel = System.Drawing.Color.Orange;
            this.GrdEmployee.Cols = 8;
            this.GrdEmployee.ColumnInfo = "8,1,0,0,0,95,Columns:";
            this.GrdEmployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdEmployee.ForeColor = System.Drawing.Color.Black;
            this.GrdEmployee.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdEmployee.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdEmployee.GridColor = System.Drawing.Color.Wheat;
            this.GrdEmployee.GridColorFixed = System.Drawing.Color.Black;
            this.GrdEmployee.Location = new System.Drawing.Point(6, 75);
            this.GrdEmployee.Name = "GrdEmployee";
            this.GrdEmployee.NodeClosedPicture = null;
            this.GrdEmployee.NodeOpenPicture = null;
            this.GrdEmployee.OutlineCol = -1;
            this.GrdEmployee.Rows = 2;
            this.GrdEmployee.Size = new System.Drawing.Size(795, 408);
            this.GrdEmployee.StyleInfo = resources.GetString("GrdEmployee.StyleInfo");
            this.GrdEmployee.TabIndex = 3;
            this.GrdEmployee.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // button1
            // 
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(591, 21);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 262;
            this.button1.Text = "&Export";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // FrmPunchChangeDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.Control;
            this.ClientSize = new System.Drawing.Size(808, 491);
            this.Controls.Add(this.GrdEmployee);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPunchChangeDetails";
            this.Text = "Punch Change Details";
            this.Activated += new System.EventHandler(this.FrmEmployeeDetails_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmEmployeeDetails_FormClosing);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmployee)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdEmployee;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label LblEffectiveDate;
        private System.Windows.Forms.TextBox TxtEmployeeDate;
        private System.Windows.Forms.Label LblS6;
        private System.Windows.Forms.Button button1;
    }
}