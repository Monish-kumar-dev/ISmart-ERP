namespace SWOT_MFG
{
    partial class FrmQuotationPreparation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmQuotationPreparation));
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtPartno = new System.Windows.Forms.TextBox();
            this.txtPartname = new System.Windows.Forms.TextBox();
            this.txtcost = new System.Windows.Forms.RadioButton();
            this.txtmaterial = new System.Windows.Forms.RadioButton();
            this.txtHour = new System.Windows.Forms.RadioButton();
            this.BtnExport = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(77, 47);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(49, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Part No :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(356, 50);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(63, 13);
            this.label2.TabIndex = 1;
            this.label2.Text = "Part Name :";
            // 
            // txtPartno
            // 
            this.txtPartno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPartno.Location = new System.Drawing.Point(153, 44);
            this.txtPartno.Name = "txtPartno";
            this.txtPartno.Size = new System.Drawing.Size(145, 20);
            this.txtPartno.TabIndex = 2;
            this.txtPartno.DoubleClick += new System.EventHandler(this.txtPartno_DoubleClick_1);
            this.txtPartno.Enter += new System.EventHandler(this.txtPartno_Enter);
            this.txtPartno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtPartno_KeyDown);
            this.txtPartno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtPartno_KeyPress_1);
            this.txtPartno.Leave += new System.EventHandler(this.txtPartno_Leave_1);
            // 
            // txtPartname
            // 
            this.txtPartname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPartname.Location = new System.Drawing.Point(451, 47);
            this.txtPartname.Name = "txtPartname";
            this.txtPartname.Size = new System.Drawing.Size(140, 20);
            this.txtPartname.TabIndex = 3;
            // 
            // txtcost
            // 
            this.txtcost.AutoSize = true;
            this.txtcost.Location = new System.Drawing.Point(163, 96);
            this.txtcost.Name = "txtcost";
            this.txtcost.Size = new System.Drawing.Size(86, 17);
            this.txtcost.TabIndex = 4;
            this.txtcost.TabStop = true;
            this.txtcost.Text = "Product Cost";
            this.txtcost.UseVisualStyleBackColor = true;
            // 
            // txtmaterial
            // 
            this.txtmaterial.AutoSize = true;
            this.txtmaterial.Location = new System.Drawing.Point(302, 96);
            this.txtmaterial.Name = "txtmaterial";
            this.txtmaterial.Size = new System.Drawing.Size(86, 17);
            this.txtmaterial.TabIndex = 5;
            this.txtmaterial.TabStop = true;
            this.txtmaterial.Text = "Raw material";
            this.txtmaterial.UseVisualStyleBackColor = true;
            // 
            // txtHour
            // 
            this.txtHour.AutoSize = true;
            this.txtHour.Location = new System.Drawing.Point(433, 96);
            this.txtHour.Name = "txtHour";
            this.txtHour.Size = new System.Drawing.Size(72, 17);
            this.txtHour.TabIndex = 6;
            this.txtHour.TabStop = true;
            this.txtHour.Text = "Man Hour";
            this.txtHour.UseVisualStyleBackColor = true;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(284, 147);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(100, 34);
            this.BtnExport.TabIndex = 8;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // FrmQuotationPreparation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(668, 256);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.txtHour);
            this.Controls.Add(this.txtmaterial);
            this.Controls.Add(this.txtcost);
            this.Controls.Add(this.txtPartname);
            this.Controls.Add(this.txtPartno);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmQuotationPreparation";
            this.Text = "frmQuotationPreparation";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtPartno;
        private System.Windows.Forms.TextBox txtPartname;
        private System.Windows.Forms.RadioButton txtcost;
        private System.Windows.Forms.RadioButton txtmaterial;
        private System.Windows.Forms.RadioButton txtHour;
        private System.Windows.Forms.Button BtnExport;
    }
}