namespace SWOT_MFG
{
    partial class SubConDCValidityDateExpiredDetails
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SubConDCValidityDateExpiredDetails));
            this.FlxTaskEntryAlert = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnOk = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxTaskEntryAlert)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxTaskEntryAlert
            // 
            this.FlxTaskEntryAlert.BackColor = System.Drawing.Color.Lavender;
            this.FlxTaskEntryAlert.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.XpThemes;
            this.FlxTaskEntryAlert.ColumnInfo = resources.GetString("FlxTaskEntryAlert.ColumnInfo");
            this.FlxTaskEntryAlert.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxTaskEntryAlert.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.FlxTaskEntryAlert.Location = new System.Drawing.Point(7, 39);
            this.FlxTaskEntryAlert.Name = "FlxTaskEntryAlert";
            this.FlxTaskEntryAlert.Rows.Count = 1;
            this.FlxTaskEntryAlert.Rows.DefaultSize = 19;
            this.FlxTaskEntryAlert.Size = new System.Drawing.Size(1164, 310);
            this.FlxTaskEntryAlert.StyleInfo = resources.GetString("FlxTaskEntryAlert.StyleInfo");
            this.FlxTaskEntryAlert.TabIndex = 14;
            this.FlxTaskEntryAlert.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlxTaskEntryAlert_KeyDown);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.Ivory;
            this.label1.Font = new System.Drawing.Font("Arial", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Maroon;
            this.label1.Location = new System.Drawing.Point(412, 13);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(294, 19);
            this.label1.TabIndex = 15;
            this.label1.Text = "SubConDcValidityDateExpiredDetails";
            // 
            // BtnOk
            // 
            this.BtnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.Font = new System.Drawing.Font("Arial", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(501, 354);
            this.BtnOk.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(154, 39);
            this.BtnOk.TabIndex = 13;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = false;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // SubConDCValidityDateExpiredDetails
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.DarkCyan;
            this.ClientSize = new System.Drawing.Size(1181, 399);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.FlxTaskEntryAlert);
            this.Controls.Add(this.BtnOk);
            this.Name = "SubConDCValidityDateExpiredDetails";
            this.Text = "SubConDCValidityDateExpiredDetails";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.SubConDCValidityDateExpiredDetails_FormClosing);
            this.Load += new System.EventHandler(this.SubConDCValidityDateExpiredDetails_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.SubConDCValidityDateExpiredDetails_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.FlxTaskEntryAlert)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnOk;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxTaskEntryAlert;
        private System.Windows.Forms.Label label1;
    }
}