namespace SWOT_MFG
{
    partial class FrmChangePasswordNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmChangePasswordNew));
            this.TxtOldPassword = new System.Windows.Forms.TextBox();
            this.label24 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtNewPassword = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtConfirmPassword = new System.Windows.Forms.TextBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.lblInvalid = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.BtnClose = new System.Windows.Forms.Button();
            this.BtnChange = new System.Windows.Forms.Button();
            this.Btncl = new System.Windows.Forms.Button();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtOldPassword
            // 
            this.TxtOldPassword.AcceptsReturn = true;
            this.TxtOldPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOldPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOldPassword.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtOldPassword.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOldPassword.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtOldPassword.Location = new System.Drawing.Point(214, 51);
            this.TxtOldPassword.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtOldPassword.MaxLength = 50;
            this.TxtOldPassword.Name = "TxtOldPassword";
            this.TxtOldPassword.PasswordChar = '*';
            this.TxtOldPassword.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtOldPassword.Size = new System.Drawing.Size(239, 21);
            this.TxtOldPassword.TabIndex = 0;
            this.TxtOldPassword.Tag = "S Old Password";
            this.TxtOldPassword.Click += new System.EventHandler(this.TxtOldPassword_Click);
            this.TxtOldPassword.TextChanged += new System.EventHandler(this.TxtOldPassword_TextChanged);
            this.TxtOldPassword.Validated += new System.EventHandler(this.TxtOldPassword_Validated);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.Blue;
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.White;
            this.label24.Location = new System.Drawing.Point(109, 54);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(103, 15);
            this.label24.TabIndex = 7;
            this.label24.Text = "Old Password :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.Blue;
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.White;
            this.label1.Location = new System.Drawing.Point(103, 82);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(109, 15);
            this.label1.TabIndex = 9;
            this.label1.Text = "New Password :";
            // 
            // TxtNewPassword
            // 
            this.TxtNewPassword.AcceptsReturn = true;
            this.TxtNewPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtNewPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtNewPassword.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtNewPassword.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNewPassword.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtNewPassword.Location = new System.Drawing.Point(214, 78);
            this.TxtNewPassword.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtNewPassword.MaxLength = 50;
            this.TxtNewPassword.Name = "TxtNewPassword";
            this.TxtNewPassword.PasswordChar = '*';
            this.TxtNewPassword.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtNewPassword.Size = new System.Drawing.Size(239, 21);
            this.TxtNewPassword.TabIndex = 1;
            this.TxtNewPassword.Tag = "S New Password";
            this.TxtNewPassword.Click += new System.EventHandler(this.TxtNewPassword_Click);
            this.TxtNewPassword.TextChanged += new System.EventHandler(this.TxtNewPassword_TextChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.Blue;
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.White;
            this.label2.Location = new System.Drawing.Point(81, 108);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(131, 15);
            this.label2.TabIndex = 11;
            this.label2.Text = "Confirm Password :";
            // 
            // TxtConfirmPassword
            // 
            this.TxtConfirmPassword.AcceptsReturn = true;
            this.TxtConfirmPassword.BackColor = System.Drawing.SystemColors.Window;
            this.TxtConfirmPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtConfirmPassword.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtConfirmPassword.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtConfirmPassword.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtConfirmPassword.Location = new System.Drawing.Point(214, 105);
            this.TxtConfirmPassword.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtConfirmPassword.MaxLength = 50;
            this.TxtConfirmPassword.Name = "TxtConfirmPassword";
            this.TxtConfirmPassword.PasswordChar = '*';
            this.TxtConfirmPassword.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtConfirmPassword.Size = new System.Drawing.Size(239, 21);
            this.TxtConfirmPassword.TabIndex = 2;
            this.TxtConfirmPassword.Tag = "S Confirm Password";
            this.TxtConfirmPassword.Click += new System.EventHandler(this.TxtConfirmPassword_Click);
            this.TxtConfirmPassword.TextChanged += new System.EventHandler(this.TxtConfirmPassword_TextChanged);
            this.TxtConfirmPassword.Validated += new System.EventHandler(this.TxtConfirmPassword_Validated);
            // 
            // panel1
            // 
            this.panel1.BackColor = System.Drawing.Color.Blue;
            this.panel1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.panel1.Controls.Add(this.Btncl);
            this.panel1.Controls.Add(this.lblInvalid);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.pictureBox1);
            this.panel1.Controls.Add(this.BtnClose);
            this.panel1.Controls.Add(this.BtnChange);
            this.panel1.Controls.Add(this.TxtNewPassword);
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.TxtOldPassword);
            this.panel1.Controls.Add(this.TxtConfirmPassword);
            this.panel1.Controls.Add(this.label24);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Location = new System.Drawing.Point(-3, -1);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(498, 222);
            this.panel1.TabIndex = 12;
            this.panel1.Paint += new System.Windows.Forms.PaintEventHandler(this.panel1_Paint);
            // 
            // lblInvalid
            // 
            this.lblInvalid.AutoSize = true;
            this.lblInvalid.BackColor = System.Drawing.Color.Blue;
            this.lblInvalid.Cursor = System.Windows.Forms.Cursors.Default;
            this.lblInvalid.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblInvalid.ForeColor = System.Drawing.Color.White;
            this.lblInvalid.Location = new System.Drawing.Point(201, 148);
            this.lblInvalid.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblInvalid.Name = "lblInvalid";
            this.lblInvalid.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.lblInvalid.Size = new System.Drawing.Size(0, 15);
            this.lblInvalid.TabIndex = 16;
            this.lblInvalid.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.Blue;
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Underline))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.White;
            this.label3.Location = new System.Drawing.Point(167, 13);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(165, 17);
            this.label3.TabIndex = 15;
            this.label3.Text = "CHANGE PASSWORD";
            // 
            // pictureBox1
            // 
            this.pictureBox1.Image = ((System.Drawing.Image)(resources.GetObject("pictureBox1.Image")));
            this.pictureBox1.Location = new System.Drawing.Point(5, 5);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(83, 78);
            this.pictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage;
            this.pictureBox1.TabIndex = 14;
            this.pictureBox1.TabStop = false;
            // 
            // BtnClose
            // 
            this.BtnClose.BackColor = System.Drawing.Color.Blue;
            this.BtnClose.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnClose.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnClose.ForeColor = System.Drawing.Color.White;
            this.BtnClose.Location = new System.Drawing.Point(255, 166);
            this.BtnClose.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnClose.Name = "BtnClose";
            this.BtnClose.Size = new System.Drawing.Size(100, 34);
            this.BtnClose.TabIndex = 4;
            this.BtnClose.Text = "&Clear";
            this.BtnClose.UseVisualStyleBackColor = false;
            this.BtnClose.Click += new System.EventHandler(this.BtnClose_Click);
            // 
            // BtnChange
            // 
            this.BtnChange.BackColor = System.Drawing.Color.Blue;
            this.BtnChange.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnChange.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnChange.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnChange.ForeColor = System.Drawing.Color.White;
            this.BtnChange.Location = new System.Drawing.Point(153, 166);
            this.BtnChange.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnChange.Name = "BtnChange";
            this.BtnChange.Size = new System.Drawing.Size(99, 34);
            this.BtnChange.TabIndex = 3;
            this.BtnChange.Text = "&Change";
            this.BtnChange.UseVisualStyleBackColor = false;
            this.BtnChange.Click += new System.EventHandler(this.BtnChange_Click);
            // 
            // Btncl
            // 
            this.Btncl.BackColor = System.Drawing.Color.Blue;
            this.Btncl.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.Btncl.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btncl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncl.ForeColor = System.Drawing.Color.White;
            this.Btncl.Location = new System.Drawing.Point(358, 166);
            this.Btncl.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.Btncl.Name = "Btncl";
            this.Btncl.Size = new System.Drawing.Size(100, 34);
            this.Btncl.TabIndex = 17;
            this.Btncl.Text = "&Close";
            this.Btncl.UseVisualStyleBackColor = false;
            this.Btncl.Visible = false;
            this.Btncl.Click += new System.EventHandler(this.Btncl_Click);
            // 
            // FrmChangePasswordNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(493, 218);
            this.Controls.Add(this.panel1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmChangePasswordNew";
            this.Text = "Change Password";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmChangePasswordNew_FormClosing);
            this.Load += new System.EventHandler(this.FrmChangePasswordNew_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmChangePasswordNew_KeyPress);
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        public System.Windows.Forms.TextBox TxtOldPassword;
        public System.Windows.Forms.Label label24;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtNewPassword;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtConfirmPassword;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Button BtnChange;
        private System.Windows.Forms.Button BtnClose;
        private System.Windows.Forms.PictureBox pictureBox1;
        public System.Windows.Forms.Label label3;
        public System.Windows.Forms.Label lblInvalid;
        private System.Windows.Forms.Button Btncl;
    }
}