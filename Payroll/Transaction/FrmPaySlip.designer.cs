namespace SWOT_MFG
{
    partial class FrmPaySlip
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPaySlip));
            this.GrpBox = new System.Windows.Forms.GroupBox();
            this.TxtContractName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtContractCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbEmpcat = new System.Windows.Forms.ComboBox();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblMonth = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.BtnReload = new System.Windows.Forms.Button();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.BtnGeneratePaySlip = new System.Windows.Forms.Button();
            this.BtnPreView = new System.Windows.Forms.Button();
            this.GrpBox.SuspendLayout();
            this.GrpBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpBox
            // 
            this.GrpBox.Controls.Add(this.TxtContractName);
            this.GrpBox.Controls.Add(this.label5);
            this.GrpBox.Controls.Add(this.TxtContractCode);
            this.GrpBox.Controls.Add(this.label3);
            this.GrpBox.Controls.Add(this.CmbEmpcat);
            this.GrpBox.Controls.Add(this.LblHelp);
            this.GrpBox.Controls.Add(this.LblS2);
            this.GrpBox.Controls.Add(this.LblS1);
            this.GrpBox.Controls.Add(this.TxtEmployeeCode);
            this.GrpBox.Controls.Add(this.LblEmployeeCode);
            this.GrpBox.Controls.Add(this.TxtYear);
            this.GrpBox.Controls.Add(this.LblYear);
            this.GrpBox.Controls.Add(this.LblMonth);
            this.GrpBox.Controls.Add(this.CmbMonth);
            this.GrpBox.Location = new System.Drawing.Point(4, 1);
            this.GrpBox.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpBox.Name = "GrpBox";
            this.GrpBox.Padding = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpBox.Size = new System.Drawing.Size(684, 268);
            this.GrpBox.TabIndex = 0;
            this.GrpBox.TabStop = false;
            this.GrpBox.Enter += new System.EventHandler(this.GrpBox_Enter);
            // 
            // TxtContractName
            // 
            this.TxtContractName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContractName.Enabled = false;
            this.TxtContractName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.TxtContractName.Location = new System.Drawing.Point(351, 126);
            this.TxtContractName.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtContractName.Name = "TxtContractName";
            this.TxtContractName.Size = new System.Drawing.Size(198, 22);
            this.TxtContractName.TabIndex = 449;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(155, 128);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(90, 15);
            this.label5.TabIndex = 448;
            this.label5.Text = "Contract Code :";
            // 
            // TxtContractCode
            // 
            this.TxtContractCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContractCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F);
            this.TxtContractCode.Location = new System.Drawing.Point(252, 126);
            this.TxtContractCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtContractCode.Name = "TxtContractCode";
            this.TxtContractCode.Size = new System.Drawing.Size(101, 22);
            this.TxtContractCode.TabIndex = 447;
            this.TxtContractCode.DoubleClick += new System.EventHandler(this.TxtContractCode_DoubleClick);
            this.TxtContractCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtContractCode_KeyDown);
            this.TxtContractCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtContractCode_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(126, 100);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(119, 15);
            this.label3.TabIndex = 446;
            this.label3.Text = "Employee Category :";
            // 
            // CmbEmpcat
            // 
            this.CmbEmpcat.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbEmpcat.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbEmpcat.FormattingEnabled = true;
            this.CmbEmpcat.Items.AddRange(new object[] {
            "",
            "Employee",
            "Consultant",
            "Staff",
            "Worker"});
            this.CmbEmpcat.Location = new System.Drawing.Point(251, 96);
            this.CmbEmpcat.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.CmbEmpcat.Name = "CmbEmpcat";
            this.CmbEmpcat.Size = new System.Drawing.Size(140, 23);
            this.CmbEmpcat.TabIndex = 445;
            this.CmbEmpcat.Tag = "";
            this.CmbEmpcat.SelectedIndexChanged += new System.EventHandler(this.CmbEmpcat_SelectedIndexChanged);
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(459, 158);
            this.LblHelp.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 8;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(524, 70);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 6;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(333, 70);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 4;
            this.LblS1.Text = "*";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(252, 155);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(199, 22);
            this.TxtEmployeeCode.TabIndex = 2;
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblEmployeeCode.Location = new System.Drawing.Point(145, 159);
            this.LblEmployeeCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblEmployeeCode.TabIndex = 7;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // TxtYear
            // 
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(417, 65);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(101, 26);
            this.TxtYear.TabIndex = 1;
            this.TxtYear.Tag = "N Year";
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            this.TxtYear.Validated += new System.EventHandler(this.TxtYear_Validated);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(369, 69);
            this.LblYear.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(41, 18);
            this.LblYear.TabIndex = 5;
            this.LblYear.Text = "Year :";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblMonth.Location = new System.Drawing.Point(197, 70);
            this.LblMonth.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 3;
            this.LblMonth.Text = "Month :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(251, 64);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(77, 26);
            this.CmbMonth.TabIndex = 0;
            this.CmbMonth.Tag = "S Month";
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.BtnReload);
            this.GrpBox2.Controls.Add(this.progressBar1);
            this.GrpBox2.Controls.Add(this.BtnGeneratePaySlip);
            this.GrpBox2.Controls.Add(this.BtnPreView);
            this.GrpBox2.Location = new System.Drawing.Point(4, 284);
            this.GrpBox2.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Padding = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.GrpBox2.Size = new System.Drawing.Size(684, 78);
            this.GrpBox2.TabIndex = 1;
            this.GrpBox2.TabStop = false;
            // 
            // BtnReload
            // 
            this.BtnReload.BackColor = System.Drawing.Color.White;
            this.BtnReload.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnReload.BackgroundImage")));
            this.BtnReload.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnReload.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnReload.ForeColor = System.Drawing.Color.White;
            this.BtnReload.Location = new System.Drawing.Point(111, 20);
            this.BtnReload.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnReload.Name = "BtnReload";
            this.BtnReload.Size = new System.Drawing.Size(100, 30);
            this.BtnReload.TabIndex = 74;
            this.BtnReload.Text = "&Reload";
            this.BtnReload.UseVisualStyleBackColor = false;
            this.BtnReload.Click += new System.EventHandler(this.BtnReload_Click);
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(448, 20);
            this.progressBar1.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(189, 23);
            this.progressBar1.TabIndex = 73;
            this.progressBar1.Visible = false;
            // 
            // BtnGeneratePaySlip
            // 
            this.BtnGeneratePaySlip.BackColor = System.Drawing.Color.White;
            this.BtnGeneratePaySlip.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGeneratePaySlip.BackgroundImage")));
            this.BtnGeneratePaySlip.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGeneratePaySlip.ForeColor = System.Drawing.Color.White;
            this.BtnGeneratePaySlip.Location = new System.Drawing.Point(448, 15);
            this.BtnGeneratePaySlip.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnGeneratePaySlip.Name = "BtnGeneratePaySlip";
            this.BtnGeneratePaySlip.Size = new System.Drawing.Size(131, 30);
            this.BtnGeneratePaySlip.TabIndex = 9;
            this.BtnGeneratePaySlip.Text = "&Generate PaySlip";
            this.BtnGeneratePaySlip.UseVisualStyleBackColor = false;
            this.BtnGeneratePaySlip.Visible = false;
            this.BtnGeneratePaySlip.Click += new System.EventHandler(this.BtnGeneratePaySlip_Click);
            // 
            // BtnPreView
            // 
            this.BtnPreView.BackColor = System.Drawing.Color.White;
            this.BtnPreView.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPreView.BackgroundImage")));
            this.BtnPreView.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPreView.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnPreView.ForeColor = System.Drawing.Color.White;
            this.BtnPreView.Location = new System.Drawing.Point(292, 15);
            this.BtnPreView.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnPreView.Name = "BtnPreView";
            this.BtnPreView.Size = new System.Drawing.Size(100, 30);
            this.BtnPreView.TabIndex = 0;
            this.BtnPreView.Text = "&Preview";
            this.BtnPreView.UseVisualStyleBackColor = false;
            this.BtnPreView.Click += new System.EventHandler(this.BtnPreView_Click);
            // 
            // FrmPaySlip
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(693, 364);
            this.Controls.Add(this.GrpBox2);
            this.Controls.Add(this.GrpBox);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPaySlip";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Pay Slip";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPaySlip_FormClosing);
            this.Load += new System.EventHandler(this.FrmPaySlip_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPaySlip_KeyPress);
            this.GrpBox.ResumeLayout(false);
            this.GrpBox.PerformLayout();
            this.GrpBox2.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpBox;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.Button BtnPreView;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Button BtnGeneratePaySlip;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.Button BtnReload;
        private System.Windows.Forms.TextBox TxtContractName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtContractCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbEmpcat;

    }
}