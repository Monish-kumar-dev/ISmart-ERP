namespace SWOT_MFG
{
    partial class FrmAccountLedger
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAccountLedger));
            this.lblFallsunderName = new System.Windows.Forms.Label();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtAccountCode = new System.Windows.Forms.TextBox();
            this.TxtAccountName = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.OptFC = new System.Windows.Forms.RadioButton();
            this.OptINR = new System.Windows.Forms.RadioButton();
            this.ChkMonthly = new System.Windows.Forms.CheckBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.SuspendLayout();
            // 
            // lblFallsunderName
            // 
            this.lblFallsunderName.AutoSize = true;
            this.lblFallsunderName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFallsunderName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.lblFallsunderName.Location = new System.Drawing.Point(49, 15);
            this.lblFallsunderName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblFallsunderName.Name = "lblFallsunderName";
            this.lblFallsunderName.Size = new System.Drawing.Size(79, 18);
            this.lblFallsunderName.TabIndex = 6;
            this.lblFallsunderName.Text = "From Date :";
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(138, 13);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtFromDate.MaxLength = 75;
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(139, 26);
            this.TxtFromDate.TabIndex = 5;
            this.TxtFromDate.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(352, 16);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(61, 18);
            this.label1.TabIndex = 8;
            this.label1.Text = "To Date :";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(418, 13);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtToDate.MaxLength = 75;
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(139, 26);
            this.TxtToDate.TabIndex = 7;
            this.TxtToDate.Tag = "";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(278, 13);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 26);
            this.DTP2.TabIndex = 9;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(559, 13);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(4);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 26);
            this.dateTimePicker1.TabIndex = 10;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(112, 98);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(100, 18);
            this.label2.TabIndex = 11;
            this.label2.Text = "Account Code :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(106, 143);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(105, 18);
            this.label3.TabIndex = 12;
            this.label3.Text = "Account Name :";
            // 
            // TxtAccountCode
            // 
            this.TxtAccountCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountCode.Location = new System.Drawing.Point(256, 97);
            this.TxtAccountCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtAccountCode.MaxLength = 75;
            this.TxtAccountCode.Name = "TxtAccountCode";
            this.TxtAccountCode.Size = new System.Drawing.Size(238, 26);
            this.TxtAccountCode.TabIndex = 13;
            this.TxtAccountCode.Tag = "";
            this.TxtAccountCode.TextChanged += new System.EventHandler(this.TxtAccountCode_TextChanged);
            this.TxtAccountCode.DoubleClick += new System.EventHandler(this.TxtAccountCode_DoubleClick);
            this.TxtAccountCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccountCode_KeyDown);
            this.TxtAccountCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccountCode_KeyPress);
            // 
            // TxtAccountName
            // 
            this.TxtAccountName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountName.Location = new System.Drawing.Point(256, 140);
            this.TxtAccountName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtAccountName.MaxLength = 75;
            this.TxtAccountName.Name = "TxtAccountName";
            this.TxtAccountName.Size = new System.Drawing.Size(238, 26);
            this.TxtAccountName.TabIndex = 14;
            this.TxtAccountName.Tag = "";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(183, 225);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 15;
            this.BtnSubmit.Text = "&Preview";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(282, 225);
            this.button1.Margin = new System.Windows.Forms.Padding(4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 16;
            this.button1.Text = "&Print";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(382, 225);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(100, 34);
            this.button2.TabIndex = 17;
            this.button2.Text = "E&xit";
            this.button2.UseVisualStyleBackColor = false;
            // 
            // OptFC
            // 
            this.OptFC.AutoSize = true;
            this.OptFC.Location = new System.Drawing.Point(334, 181);
            this.OptFC.Name = "OptFC";
            this.OptFC.Size = new System.Drawing.Size(41, 22);
            this.OptFC.TabIndex = 20;
            this.OptFC.TabStop = true;
            this.OptFC.Text = "FC";
            this.OptFC.UseVisualStyleBackColor = true;
            this.OptFC.Visible = false;
            // 
            // OptINR
            // 
            this.OptINR.AutoSize = true;
            this.OptINR.Checked = true;
            this.OptINR.Location = new System.Drawing.Point(278, 181);
            this.OptINR.Name = "OptINR";
            this.OptINR.Size = new System.Drawing.Size(48, 22);
            this.OptINR.TabIndex = 21;
            this.OptINR.TabStop = true;
            this.OptINR.Text = "INR";
            this.OptINR.UseVisualStyleBackColor = true;
            this.OptINR.Visible = false;
            // 
            // ChkMonthly
            // 
            this.ChkMonthly.AutoSize = true;
            this.ChkMonthly.Location = new System.Drawing.Point(501, 98);
            this.ChkMonthly.Name = "ChkMonthly";
            this.ChkMonthly.Size = new System.Drawing.Size(80, 22);
            this.ChkMonthly.TabIndex = 23;
            this.ChkMonthly.Text = "Monthly";
            this.ChkMonthly.UseVisualStyleBackColor = true;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(255, 59);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 75;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(93, 26);
            this.TxtLocCode.TabIndex = 25;
            this.TxtLocCode.Tag = "";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(112, 60);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(101, 18);
            this.label4.TabIndex = 24;
            this.label4.Text = "Location Code :";
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(255, 59);
            this.TxtLocName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocName.MaxLength = 75;
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(238, 26);
            this.TxtLocName.TabIndex = 26;
            this.TxtLocName.Tag = "";
            this.TxtLocName.DoubleClick += new System.EventHandler(this.TxtLocName_DoubleClick);
            this.TxtLocName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocName_KeyDown);
            this.TxtLocName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocName_KeyPress);
            // 
            // FrmAccountLedger
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(664, 277);
            this.Controls.Add(this.TxtLocName);
            this.Controls.Add(this.TxtLocCode);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.ChkMonthly);
            this.Controls.Add(this.OptINR);
            this.Controls.Add(this.OptFC);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.TxtAccountName);
            this.Controls.Add(this.TxtAccountCode);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtToDate);
            this.Controls.Add(this.lblFallsunderName);
            this.Controls.Add(this.TxtFromDate);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAccountLedger";
            this.Text = "Abstract";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAccountLedger_FormClosing);
            this.Load += new System.EventHandler(this.FrmAccountLedger_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmAccountLedger_KeyPress);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label lblFallsunderName;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtAccountCode;
        private System.Windows.Forms.TextBox TxtAccountName;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.RadioButton OptFC;
        private System.Windows.Forms.RadioButton OptINR;
        private System.Windows.Forms.CheckBox ChkMonthly;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtLocName;
    }
}