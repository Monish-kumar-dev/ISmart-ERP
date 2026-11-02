namespace SWOT_MFG
{
    partial class FrmIncomeTax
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmIncomeTax));
            this.LblAccountingYear = new System.Windows.Forms.Label();
            this.TxtAccountingYear = new System.Windows.Forms.TextBox();
            this.LblExemption = new System.Windows.Forms.Label();
            this.TxtExemption = new System.Windows.Forms.TextBox();
            this.LblSlap1 = new System.Windows.Forms.Label();
            this.LblSlap2 = new System.Windows.Forms.Label();
            this.LblSlap3 = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSlap1From = new System.Windows.Forms.TextBox();
            this.TxtSlap1To = new System.Windows.Forms.TextBox();
            this.TxtSlap2To = new System.Windows.Forms.TextBox();
            this.TxtSlap2From = new System.Windows.Forms.TextBox();
            this.TxtSlap3To = new System.Windows.Forms.TextBox();
            this.TxtSlap3From = new System.Windows.Forms.TextBox();
            this.TxtSlap1Per = new System.Windows.Forms.TextBox();
            this.TxtSlap2Per = new System.Windows.Forms.TextBox();
            this.TxtSlap3Per = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblAccountingYear
            // 
            this.LblAccountingYear.AutoSize = true;
            this.LblAccountingYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccountingYear.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAccountingYear.Location = new System.Drawing.Point(23, 24);
            this.LblAccountingYear.Name = "LblAccountingYear";
            this.LblAccountingYear.Size = new System.Drawing.Size(101, 15);
            this.LblAccountingYear.TabIndex = 6;
            this.LblAccountingYear.Text = "Accounting Year :";
            // 
            // TxtAccountingYear
            // 
            this.TxtAccountingYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountingYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountingYear.Location = new System.Drawing.Point(128, 23);
            this.TxtAccountingYear.MaxLength = 50;
            this.TxtAccountingYear.Name = "TxtAccountingYear";
            this.TxtAccountingYear.ReadOnly = true;
            this.TxtAccountingYear.Size = new System.Drawing.Size(125, 21);
            this.TxtAccountingYear.TabIndex = 0;
            this.TxtAccountingYear.Tag = "S Accounting Year";
            // 
            // LblExemption
            // 
            this.LblExemption.AutoSize = true;
            this.LblExemption.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblExemption.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblExemption.Location = new System.Drawing.Point(302, 24);
            this.LblExemption.Name = "LblExemption";
            this.LblExemption.Size = new System.Drawing.Size(72, 15);
            this.LblExemption.TabIndex = 8;
            this.LblExemption.Text = "Exemption :";
            // 
            // TxtExemption
            // 
            this.TxtExemption.BackColor = System.Drawing.SystemColors.Window;
            this.TxtExemption.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtExemption.Location = new System.Drawing.Point(378, 23);
            this.TxtExemption.MaxLength = 15;
            this.TxtExemption.Name = "TxtExemption";
            this.TxtExemption.Size = new System.Drawing.Size(125, 21);
            this.TxtExemption.TabIndex = 1;
            this.TxtExemption.Tag = "N Exemption";
            this.TxtExemption.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtExemption.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtExemption_KeyPress);
            this.TxtExemption.Validated += new System.EventHandler(this.TxtExemption_Validated);
            // 
            // LblSlap1
            // 
            this.LblSlap1.AutoSize = true;
            this.LblSlap1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSlap1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSlap1.Location = new System.Drawing.Point(77, 82);
            this.LblSlap1.Name = "LblSlap1";
            this.LblSlap1.Size = new System.Drawing.Size(48, 15);
            this.LblSlap1.TabIndex = 9;
            this.LblSlap1.Text = "Slab 1 :";
            // 
            // LblSlap2
            // 
            this.LblSlap2.AutoSize = true;
            this.LblSlap2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSlap2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSlap2.Location = new System.Drawing.Point(77, 109);
            this.LblSlap2.Name = "LblSlap2";
            this.LblSlap2.Size = new System.Drawing.Size(48, 15);
            this.LblSlap2.TabIndex = 10;
            this.LblSlap2.Text = "Slab 2 :";
            // 
            // LblSlap3
            // 
            this.LblSlap3.AutoSize = true;
            this.LblSlap3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSlap3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSlap3.Location = new System.Drawing.Point(77, 137);
            this.LblSlap3.Name = "LblSlap3";
            this.LblSlap3.Size = new System.Drawing.Size(48, 15);
            this.LblSlap3.TabIndex = 11;
            this.LblSlap3.Text = "Slab 3 :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(169, 58);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(36, 15);
            this.LblFrom.TabIndex = 12;
            this.LblFrom.Text = "From";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(321, 60);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(21, 15);
            this.LblTo.TabIndex = 13;
            this.LblTo.Text = "To";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(430, 58);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(18, 15);
            this.label1.TabIndex = 14;
            this.label1.Text = "%";
            // 
            // TxtSlap1From
            // 
            this.TxtSlap1From.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap1From.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap1From.Location = new System.Drawing.Point(131, 78);
            this.TxtSlap1From.MaxLength = 15;
            this.TxtSlap1From.Name = "TxtSlap1From";
            this.TxtSlap1From.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap1From.TabIndex = 2;
            this.TxtSlap1From.Tag = "";
            this.TxtSlap1From.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap1From.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap1From_KeyPress);
            this.TxtSlap1From.Validated += new System.EventHandler(this.TxtSlap1From_Validated);
            // 
            // TxtSlap1To
            // 
            this.TxtSlap1To.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap1To.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap1To.Location = new System.Drawing.Point(271, 78);
            this.TxtSlap1To.MaxLength = 15;
            this.TxtSlap1To.Name = "TxtSlap1To";
            this.TxtSlap1To.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap1To.TabIndex = 3;
            this.TxtSlap1To.Tag = "";
            this.TxtSlap1To.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap1To.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap1To_KeyPress);
            this.TxtSlap1To.Validated += new System.EventHandler(this.TxtSlap1To_Validated);
            // 
            // TxtSlap2To
            // 
            this.TxtSlap2To.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap2To.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap2To.Location = new System.Drawing.Point(271, 106);
            this.TxtSlap2To.MaxLength = 15;
            this.TxtSlap2To.Name = "TxtSlap2To";
            this.TxtSlap2To.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap2To.TabIndex = 6;
            this.TxtSlap2To.Tag = "";
            this.TxtSlap2To.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap2To.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap2To_KeyPress);
            this.TxtSlap2To.Validated += new System.EventHandler(this.TxtSlap2To_Validated);
            // 
            // TxtSlap2From
            // 
            this.TxtSlap2From.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap2From.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap2From.Location = new System.Drawing.Point(131, 106);
            this.TxtSlap2From.MaxLength = 15;
            this.TxtSlap2From.Name = "TxtSlap2From";
            this.TxtSlap2From.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap2From.TabIndex = 5;
            this.TxtSlap2From.Tag = "";
            this.TxtSlap2From.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap2From.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap2From_KeyPress);
            this.TxtSlap2From.Validated += new System.EventHandler(this.TxtSlap2From_Validated);
            // 
            // TxtSlap3To
            // 
            this.TxtSlap3To.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap3To.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap3To.Location = new System.Drawing.Point(271, 135);
            this.TxtSlap3To.MaxLength = 15;
            this.TxtSlap3To.Name = "TxtSlap3To";
            this.TxtSlap3To.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap3To.TabIndex = 9;
            this.TxtSlap3To.Tag = "";
            this.TxtSlap3To.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap3To.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap3To_KeyPress);
            this.TxtSlap3To.Validated += new System.EventHandler(this.TxtSlap3To_Validated);
            // 
            // TxtSlap3From
            // 
            this.TxtSlap3From.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap3From.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap3From.Location = new System.Drawing.Point(131, 135);
            this.TxtSlap3From.MaxLength = 15;
            this.TxtSlap3From.Name = "TxtSlap3From";
            this.TxtSlap3From.Size = new System.Drawing.Size(125, 21);
            this.TxtSlap3From.TabIndex = 8;
            this.TxtSlap3From.Tag = "";
            this.TxtSlap3From.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap3From.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap3From_KeyPress);
            this.TxtSlap3From.Validated += new System.EventHandler(this.TxtSlap3From_Validated);
            // 
            // TxtSlap1Per
            // 
            this.TxtSlap1Per.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap1Per.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap1Per.Location = new System.Drawing.Point(413, 78);
            this.TxtSlap1Per.MaxLength = 5;
            this.TxtSlap1Per.Name = "TxtSlap1Per";
            this.TxtSlap1Per.Size = new System.Drawing.Size(50, 21);
            this.TxtSlap1Per.TabIndex = 4;
            this.TxtSlap1Per.Tag = "";
            this.TxtSlap1Per.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap1Per.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap1Per_KeyPress);
            // 
            // TxtSlap2Per
            // 
            this.TxtSlap2Per.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap2Per.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap2Per.Location = new System.Drawing.Point(413, 106);
            this.TxtSlap2Per.MaxLength = 5;
            this.TxtSlap2Per.Name = "TxtSlap2Per";
            this.TxtSlap2Per.Size = new System.Drawing.Size(50, 21);
            this.TxtSlap2Per.TabIndex = 7;
            this.TxtSlap2Per.Tag = "";
            this.TxtSlap2Per.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap2Per.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap2Per_KeyPress);
            // 
            // TxtSlap3Per
            // 
            this.TxtSlap3Per.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSlap3Per.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSlap3Per.Location = new System.Drawing.Point(413, 135);
            this.TxtSlap3Per.MaxLength = 5;
            this.TxtSlap3Per.Name = "TxtSlap3Per";
            this.TxtSlap3Per.Size = new System.Drawing.Size(50, 21);
            this.TxtSlap3Per.TabIndex = 10;
            this.TxtSlap3Per.Tag = "";
            this.TxtSlap3Per.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtSlap3Per.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSlap3Per_KeyPress);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(164, 176);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 11;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(265, 176);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 12;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblAccountingYear);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.TxtAccountingYear);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.TxtExemption);
            this.groupBox1.Controls.Add(this.TxtSlap3Per);
            this.groupBox1.Controls.Add(this.LblExemption);
            this.groupBox1.Controls.Add(this.TxtSlap2Per);
            this.groupBox1.Controls.Add(this.LblSlap1);
            this.groupBox1.Controls.Add(this.TxtSlap1Per);
            this.groupBox1.Controls.Add(this.LblSlap2);
            this.groupBox1.Controls.Add(this.TxtSlap3To);
            this.groupBox1.Controls.Add(this.LblSlap3);
            this.groupBox1.Controls.Add(this.TxtSlap3From);
            this.groupBox1.Controls.Add(this.LblFrom);
            this.groupBox1.Controls.Add(this.TxtSlap2To);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.TxtSlap2From);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtSlap1To);
            this.groupBox1.Controls.Add(this.TxtSlap1From);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(5, -3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(522, 219);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // FrmIncomeTax
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(533, 221);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmIncomeTax";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Income Tax";
            this.Activated += new System.EventHandler(this.FrmIncomeTax_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmIncomeTax_FormClosing);
            this.Load += new System.EventHandler(this.FrmIncomeTax_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmIncomeTax_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblAccountingYear;
        private System.Windows.Forms.TextBox TxtAccountingYear;
        private System.Windows.Forms.Label LblExemption;
        private System.Windows.Forms.TextBox TxtExemption;
        private System.Windows.Forms.Label LblSlap1;
        private System.Windows.Forms.Label LblSlap2;
        private System.Windows.Forms.Label LblSlap3;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSlap1From;
        private System.Windows.Forms.TextBox TxtSlap1To;
        private System.Windows.Forms.TextBox TxtSlap2To;
        private System.Windows.Forms.TextBox TxtSlap2From;
        private System.Windows.Forms.TextBox TxtSlap3To;
        private System.Windows.Forms.TextBox TxtSlap3From;
        private System.Windows.Forms.TextBox TxtSlap1Per;
        private System.Windows.Forms.TextBox TxtSlap2Per;
        private System.Windows.Forms.TextBox TxtSlap3Per;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}