namespace SWOT_MFG
{
    partial class GateAlert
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(GateAlert));
            this.BtnOk = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.GridInspecPending = new C1.Win.C1FlexGrid.C1FlexGrid();
            ((System.ComponentModel.ISupportInitialize)(this.GridInspecPending)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnOk
            // 
            this.BtnOk.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(339, 368);
            this.BtnOk.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(112, 30);
            this.BtnOk.TabIndex = 12;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = false;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.MediumPurple;
            this.label2.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 10F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.Control;
            this.label2.Location = new System.Drawing.Point(271, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(195, 19);
            this.label2.TabIndex = 14;
            this.label2.Text = "GateInward Pending Alert";
            // 
            // GridInspecPending
            // 
            this.GridInspecPending.BackColor = System.Drawing.Color.GhostWhite;
            this.GridInspecPending.ColumnInfo = resources.GetString("GridInspecPending.ColumnInfo");
            this.GridInspecPending.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold);
            this.GridInspecPending.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GridInspecPending.Location = new System.Drawing.Point(12, 52);
            this.GridInspecPending.Name = "GridInspecPending";
            this.GridInspecPending.Rows.Count = 1;
            this.GridInspecPending.Rows.DefaultSize = 19;
            this.GridInspecPending.Size = new System.Drawing.Size(852, 310);
            this.GridInspecPending.StyleInfo = resources.GetString("GridInspecPending.StyleInfo");
            this.GridInspecPending.TabIndex = 15;
            // 
            // GateAlert
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.WhiteSmoke;
            this.ClientSize = new System.Drawing.Size(876, 405);
            this.Controls.Add(this.GridInspecPending);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.BtnOk);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "GateAlert";
            this.Text = "Pending Alert";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.CaliEntryAlert_FormClosing);
            this.Load += new System.EventHandler(this.CaliEntryAlert_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CaliEntryAlert_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridInspecPending)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnOk;
        private System.Windows.Forms.Label label2;
        private C1.Win.C1FlexGrid.C1FlexGrid GridInspecPending;
    }
}