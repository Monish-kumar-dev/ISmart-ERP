namespace SWOT_MFG
{
    partial class FrmAttendancePunchReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAttendancePunchReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnTransfer = new System.Windows.Forms.Button();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblMonth = new System.Windows.Forms.Label();
            this.LblType = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnTransfer);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.DTP3);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtDate);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.LblMonth);
            this.groupBox1.Controls.Add(this.LblType);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Location = new System.Drawing.Point(1, 1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(446, 197);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // BtnTransfer
            // 
            this.BtnTransfer.BackColor = System.Drawing.Color.White;
            this.BtnTransfer.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnTransfer.BackgroundImage")));
            this.BtnTransfer.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnTransfer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnTransfer.ForeColor = System.Drawing.Color.White;
            this.BtnTransfer.Location = new System.Drawing.Point(236, 133);
            this.BtnTransfer.Name = "BtnTransfer";
            this.BtnTransfer.Size = new System.Drawing.Size(110, 45);
            this.BtnTransfer.TabIndex = 12;
            this.BtnTransfer.Text = "&Transfer";
            this.BtnTransfer.UseVisualStyleBackColor = false;
            this.BtnTransfer.Click += new System.EventHandler(this.BtnTransfer_Click);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Location = new System.Drawing.Point(233, 95);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(52, 13);
            this.LblToDate.TabIndex = 10;
            this.LblToDate.Text = "To Date :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Location = new System.Drawing.Point(223, 62);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(62, 13);
            this.LblFromDate.TabIndex = 9;
            this.LblFromDate.Text = "From Date :";
            // 
            // DTP3
            // 
            this.DTP3.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP3.Location = new System.Drawing.Point(291, 89);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(91, 20);
            this.DTP3.TabIndex = 8;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(291, 56);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(91, 20);
            this.DTP2.TabIndex = 7;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(161, 92);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 6;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtDate
            // 
            this.TxtDate.Location = new System.Drawing.Point(77, 92);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(85, 20);
            this.TxtDate.TabIndex = 5;
            // 
            // CmbMonth
            // 
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December",
            "January",
            "February",
            "March"});
            this.CmbMonth.Location = new System.Drawing.Point(77, 59);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(121, 21);
            this.CmbMonth.TabIndex = 4;
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Location = new System.Drawing.Point(34, 95);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(36, 13);
            this.LblDate.TabIndex = 3;
            this.LblDate.Text = "Date :";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Location = new System.Drawing.Point(28, 62);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(43, 13);
            this.LblMonth.TabIndex = 2;
            this.LblMonth.Text = "Month :";
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Location = new System.Drawing.Point(34, 27);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(37, 13);
            this.LblType.TabIndex = 1;
            this.LblType.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Date",
            "Month"});
            this.CmbType.Location = new System.Drawing.Point(77, 24);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 0;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // FrmAttendancePunchReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(453, 202);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAttendancePunchReport";
            this.Text = "Attendance Punch Report";
            this.Load += new System.EventHandler(this.FrmAttendancePunchReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Button BtnTransfer;
    }
}