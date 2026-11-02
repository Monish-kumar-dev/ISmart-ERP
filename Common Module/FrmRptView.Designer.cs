namespace SWOT_MFG
{
    partial class FrmRptView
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRptView));
            this.CryRtpViewer = new CrystalDecisions.Windows.Forms.CrystalReportViewer();
            this.SuspendLayout();
            // 
            // CryRtpViewer
            // 
            this.CryRtpViewer.ActiveViewIndex = -1;
            this.CryRtpViewer.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.CryRtpViewer.Cursor = System.Windows.Forms.Cursors.Default;
            this.CryRtpViewer.Dock = System.Windows.Forms.DockStyle.Fill;
            this.CryRtpViewer.Location = new System.Drawing.Point(0, 0);
            this.CryRtpViewer.Name = "CryRtpViewer";
            this.CryRtpViewer.Size = new System.Drawing.Size(866, 600);
            this.CryRtpViewer.TabIndex = 0;
            this.CryRtpViewer.Load += new System.EventHandler(this.CryRtpViewer_Load);
            // 
            // FrmRptView
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(866, 600);
            this.Controls.Add(this.CryRtpViewer);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(4);
            this.Name = "FrmRptView";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Report Viwer";
            this.WindowState = System.Windows.Forms.FormWindowState.Maximized;
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmRptView_FormClosing);
            this.Load += new System.EventHandler(this.FrmRptView_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmRptView_KeyPress);
            this.ResumeLayout(false);

        }

        #endregion

        private CrystalDecisions.Windows.Forms.CrystalReportViewer CryRtpViewer;

    }
}