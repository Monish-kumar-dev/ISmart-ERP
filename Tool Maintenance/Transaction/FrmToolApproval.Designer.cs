namespace SWOT_MFG
{
    partial class FrmToolApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmToolApproval));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnApprove = new System.Windows.Forms.Button();
            this.GrdTollApprove = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTollApprove)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnApprove);
            this.groupBox1.Controls.Add(this.GrdTollApprove);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(682, 376);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.ForeColor = System.Drawing.Color.Blue;
            this.BtnRefresh.Location = new System.Drawing.Point(590, 182);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 441;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnApprove
            // 
            this.BtnApprove.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnApprove.ForeColor = System.Drawing.Color.Blue;
            this.BtnApprove.Location = new System.Drawing.Point(590, 135);
            this.BtnApprove.Name = "BtnApprove";
            this.BtnApprove.Size = new System.Drawing.Size(75, 23);
            this.BtnApprove.TabIndex = 440;
            this.BtnApprove.Text = "&Approve";
            this.BtnApprove.UseVisualStyleBackColor = true;
            this.BtnApprove.Click += new System.EventHandler(this.BtnApprove_Click);
            // 
            // GrdTollApprove
            // 
            this.GrdTollApprove.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdTollApprove.AutoGenerateColumns = false;
            this.GrdTollApprove.ColumnInfo = resources.GetString("GrdTollApprove.ColumnInfo");
            this.GrdTollApprove.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTollApprove.Location = new System.Drawing.Point(36, 30);
            this.GrdTollApprove.Name = "GrdTollApprove";
            this.GrdTollApprove.Rows.Count = 2;
            this.GrdTollApprove.Rows.DefaultSize = 20;
            this.GrdTollApprove.Size = new System.Drawing.Size(530, 316);
            this.GrdTollApprove.TabIndex = 439;
            this.GrdTollApprove.TabStop = false;
            // 
            // FrmToolApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(682, 376);
            this.Controls.Add(this.groupBox1);
            this.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmToolApproval";
            this.Text = "Design Approval";
            this.Load += new System.EventHandler(this.FrmToolApproval_Load);
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTollApprove)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnApprove;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdTollApprove;
    }
}