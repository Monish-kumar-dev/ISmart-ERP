namespace SWOT_MFG
{
    partial class FrmRFQApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRFQApproval));
            this.GrdRfqAp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnRefresh = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdRfqAp)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdRfqAp
            // 
            this.GrdRfqAp.AutoGenerateColumns = false;
            this.GrdRfqAp.ColumnInfo = resources.GetString("GrdRfqAp.ColumnInfo");
            this.GrdRfqAp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdRfqAp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdRfqAp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdRfqAp.Location = new System.Drawing.Point(60, 46);
            this.GrdRfqAp.Name = "GrdRfqAp";
            this.GrdRfqAp.Rows.Count = 2;
            this.GrdRfqAp.Rows.DefaultSize = 20;
            this.GrdRfqAp.Size = new System.Drawing.Size(790, 386);
            this.GrdRfqAp.StyleInfo = resources.GetString("GrdRfqAp.StyleInfo");
            this.GrdRfqAp.TabIndex = 440;
            this.GrdRfqAp.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdRfqAp_MouseClick);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatAppearance.BorderSize = 2;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.LightSeaGreen;
            this.BtnRefresh.Location = new System.Drawing.Point(771, 8);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 451;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FrmRFQApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(915, 452);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.GrdRfqAp);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmRFQApproval";
            this.Text = "RFQ  Approval";
            this.Load += new System.EventHandler(this.FrmRFQApproval_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdRfqAp)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdRfqAp;
        private System.Windows.Forms.Button BtnRefresh;
    }
}