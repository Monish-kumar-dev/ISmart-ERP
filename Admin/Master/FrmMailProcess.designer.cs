namespace SWOT_MFG
{
    partial class FrmMailProcess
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMailProcess));
            this.FlexMailProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblRevRec = new System.Windows.Forms.Label();
            this.TxtRevRec = new System.Windows.Forms.TextBox();
            this.LblRevNo = new System.Windows.Forms.Label();
            this.txtCustRev = new System.Windows.Forms.TextBox();
            this.ChkRev = new System.Windows.Forms.CheckBox();
            this.txtRevDt = new System.Windows.Forms.TextBox();
            this.LblRevDate = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.Txtserver = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtuserName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtPassword = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtPasswordlock = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.FlexMailProcess)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // FlexMailProcess
            // 
            this.FlexMailProcess.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexMailProcess.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlexMailProcess.ColumnInfo = resources.GetString("FlexMailProcess.ColumnInfo");
            this.FlexMailProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexMailProcess.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexMailProcess.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexMailProcess.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexMailProcess.Location = new System.Drawing.Point(8, 68);
            this.FlexMailProcess.Name = "FlexMailProcess";
            this.FlexMailProcess.Rows.Count = 2;
            this.FlexMailProcess.Rows.DefaultSize = 20;
            this.FlexMailProcess.Rows.MaxSize = 40;
            this.FlexMailProcess.Rows.MinSize = 20;
            this.FlexMailProcess.ShowCursor = true;
            this.FlexMailProcess.Size = new System.Drawing.Size(1154, 444);
            this.FlexMailProcess.StyleInfo = resources.GetString("FlexMailProcess.StyleInfo");
            this.FlexMailProcess.TabIndex = 8;
            this.FlexMailProcess.Tag = "SSSOO";
            this.FlexMailProcess.BeforeEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlexMailProcess_BeforeEdit);
            this.FlexMailProcess.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlexMailProcess_AfterEdit);
            this.FlexMailProcess.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlexMailProcess_SetupEditor_1);
            this.FlexMailProcess.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexMailProcess_KeyDown_1);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(578, 520);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(499, 520);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(32, 44);
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(160, 21);
            this.textBox1.TabIndex = 7;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.textBox1);
            this.groupBox1.Location = new System.Drawing.Point(883, 82);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(200, 100);
            this.groupBox1.TabIndex = 9;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "groupBox1";
            this.groupBox1.Visible = false;
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(812, 9);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(13, 15);
            this.LblS3.TabIndex = 289;
            this.LblS3.Text = "*";
            this.LblS3.Visible = false;
            // 
            // LblRevRec
            // 
            this.LblRevRec.AutoSize = true;
            this.LblRevRec.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblRevRec.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevRec.Location = new System.Drawing.Point(701, 6);
            this.LblRevRec.Name = "LblRevRec";
            this.LblRevRec.Size = new System.Drawing.Size(109, 15);
            this.LblRevRec.TabIndex = 288;
            this.LblRevRec.Text = " Revision Reason :";
            this.LblRevRec.Visible = false;
            // 
            // TxtRevRec
            // 
            this.TxtRevRec.BackColor = System.Drawing.Color.White;
            this.TxtRevRec.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRevRec.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRevRec.Location = new System.Drawing.Point(830, 7);
            this.TxtRevRec.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.TxtRevRec.Multiline = true;
            this.TxtRevRec.Name = "TxtRevRec";
            this.TxtRevRec.Size = new System.Drawing.Size(325, 31);
            this.TxtRevRec.TabIndex = 286;
            this.TxtRevRec.Visible = false;
            // 
            // LblRevNo
            // 
            this.LblRevNo.AutoSize = true;
            this.LblRevNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblRevNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevNo.Location = new System.Drawing.Point(38, 9);
            this.LblRevNo.Name = "LblRevNo";
            this.LblRevNo.Size = new System.Drawing.Size(82, 15);
            this.LblRevNo.TabIndex = 287;
            this.LblRevNo.Text = " Revision No :";
            this.LblRevNo.Visible = false;
            // 
            // txtCustRev
            // 
            this.txtCustRev.BackColor = System.Drawing.Color.White;
            this.txtCustRev.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCustRev.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCustRev.Location = new System.Drawing.Point(131, 6);
            this.txtCustRev.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.txtCustRev.Name = "txtCustRev";
            this.txtCustRev.Size = new System.Drawing.Size(145, 21);
            this.txtCustRev.TabIndex = 283;
            this.txtCustRev.Visible = false;
            // 
            // ChkRev
            // 
            this.ChkRev.AutoSize = true;
            this.ChkRev.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkRev.Location = new System.Drawing.Point(402, 6);
            this.ChkRev.Name = "ChkRev";
            this.ChkRev.Size = new System.Drawing.Size(73, 19);
            this.ChkRev.TabIndex = 284;
            this.ChkRev.Text = "Revision";
            this.ChkRev.UseVisualStyleBackColor = true;
            this.ChkRev.Visible = false;
            this.ChkRev.CheckedChanged += new System.EventHandler(this.ChkRev_CheckedChanged);
            // 
            // txtRevDt
            // 
            this.txtRevDt.BackColor = System.Drawing.Color.White;
            this.txtRevDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevDt.Enabled = false;
            this.txtRevDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevDt.Location = new System.Drawing.Point(579, 6);
            this.txtRevDt.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.txtRevDt.Name = "txtRevDt";
            this.txtRevDt.Size = new System.Drawing.Size(105, 21);
            this.txtRevDt.TabIndex = 285;
            this.txtRevDt.Visible = false;
            // 
            // LblRevDate
            // 
            this.LblRevDate.AutoSize = true;
            this.LblRevDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRevDate.Location = new System.Drawing.Point(507, 8);
            this.LblRevDate.Name = "LblRevDate";
            this.LblRevDate.Size = new System.Drawing.Size(66, 15);
            this.LblRevDate.TabIndex = 290;
            this.LblRevDate.Text = "Rev. Date :";
            this.LblRevDate.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(35, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(85, 15);
            this.label1.TabIndex = 292;
            this.label1.Text = "SMTP Server :";
            // 
            // Txtserver
            // 
            this.Txtserver.BackColor = System.Drawing.Color.White;
            this.Txtserver.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtserver.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtserver.Location = new System.Drawing.Point(131, 37);
            this.Txtserver.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.Txtserver.Name = "Txtserver";
            this.Txtserver.Size = new System.Drawing.Size(217, 21);
            this.Txtserver.TabIndex = 291;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(355, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(76, 15);
            this.label2.TabIndex = 294;
            this.label2.Text = "User Name :";
            // 
            // TxtuserName
            // 
            this.TxtuserName.BackColor = System.Drawing.Color.White;
            this.TxtuserName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtuserName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtuserName.Location = new System.Drawing.Point(435, 38);
            this.TxtuserName.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.TxtuserName.Name = "TxtuserName";
            this.TxtuserName.Size = new System.Drawing.Size(146, 21);
            this.TxtuserName.TabIndex = 293;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(591, 42);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(70, 15);
            this.label3.TabIndex = 296;
            this.label3.Text = "Pass word :";
            // 
            // TxtPassword
            // 
            this.TxtPassword.BackColor = System.Drawing.Color.White;
            this.TxtPassword.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPassword.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPassword.Location = new System.Drawing.Point(664, 40);
            this.TxtPassword.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.TxtPassword.Name = "TxtPassword";
            this.TxtPassword.Size = new System.Drawing.Size(163, 21);
            this.TxtPassword.TabIndex = 295;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(860, 43);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(126, 15);
            this.label4.TabIndex = 298;
            this.label4.Text = "Password Lock Days :";
            // 
            // txtPasswordlock
            // 
            this.txtPasswordlock.BackColor = System.Drawing.Color.White;
            this.txtPasswordlock.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPasswordlock.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPasswordlock.Location = new System.Drawing.Point(995, 41);
            this.txtPasswordlock.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.txtPasswordlock.Name = "txtPasswordlock";
            this.txtPasswordlock.Size = new System.Drawing.Size(59, 21);
            this.txtPasswordlock.TabIndex = 297;
            this.txtPasswordlock.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // FrmMailProcess
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1167, 553);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.txtPasswordlock);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtPassword);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtuserName);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.Txtserver);
            this.Controls.Add(this.LblRevDate);
            this.Controls.Add(this.LblS3);
            this.Controls.Add(this.LblRevRec);
            this.Controls.Add(this.TxtRevRec);
            this.Controls.Add(this.LblRevNo);
            this.Controls.Add(this.txtCustRev);
            this.Controls.Add(this.ChkRev);
            this.Controls.Add(this.txtRevDt);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.FlexMailProcess);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMailProcess";
            this.Text = "Mail Process";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMailProcess_FormClosing);
            this.Load += new System.EventHandler(this.FrmMailProcess_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlexMailProcess)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlexMailProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblRevRec;
        private System.Windows.Forms.TextBox TxtRevRec;
        private System.Windows.Forms.Label LblRevNo;
        private System.Windows.Forms.TextBox txtCustRev;
        private System.Windows.Forms.CheckBox ChkRev;
        private System.Windows.Forms.TextBox txtRevDt;
        private System.Windows.Forms.Label LblRevDate;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox Txtserver;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtuserName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtPassword;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtPasswordlock;

    }
}