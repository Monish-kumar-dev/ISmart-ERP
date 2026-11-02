namespace SWOT_MFG
{
    partial class RiskAnalysisAlert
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(RiskAnalysisAlert));
            this.GrdCaliEntryAlert = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnOk = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryAlert)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdCaliEntryAlert
            // 
            this.GrdCaliEntryAlert.BackColor = System.Drawing.Color.White;
            this.GrdCaliEntryAlert.ColumnInfo = resources.GetString("GrdCaliEntryAlert.ColumnInfo");
            this.GrdCaliEntryAlert.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdCaliEntryAlert.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.GrdCaliEntryAlert.Location = new System.Drawing.Point(8, 22);
            this.GrdCaliEntryAlert.Name = "GrdCaliEntryAlert";
            this.GrdCaliEntryAlert.Rows.Count = 1;
            this.GrdCaliEntryAlert.Rows.DefaultSize = 19;
            this.GrdCaliEntryAlert.Size = new System.Drawing.Size(701, 258);
            this.GrdCaliEntryAlert.StyleInfo = resources.GetString("GrdCaliEntryAlert.StyleInfo");
            this.GrdCaliEntryAlert.TabIndex = 0;
            // 
            // BtnOk
            // 
            this.BtnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(311, 291);
            this.BtnOk.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(112, 30);
            this.BtnOk.TabIndex = 12;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = false;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // RiskAnalysisAlert
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(192)))), ((int)(((byte)(192)))));
            this.ClientSize = new System.Drawing.Size(717, 328);
            this.Controls.Add(this.BtnOk);
            this.Controls.Add(this.GrdCaliEntryAlert);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "RiskAnalysisAlert";
            this.Tag = "Risk Analysis Alert";
            this.Text = "Risk Analysis Alert";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.CaliEntryAlert_FormClosing);
            this.Load += new System.EventHandler(this.CaliEntryAlert_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CaliEntryAlert_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryAlert)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdCaliEntryAlert;
        private System.Windows.Forms.Button BtnOk;
    }
}