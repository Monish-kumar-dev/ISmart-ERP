namespace SWOT_MFG
{
    partial class ScheduleApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ScheduleApproval));
            this.GridPurIndApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.btnrefresh = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).BeginInit();
            this.SuspendLayout();
            // 
            // GridPurIndApp
            // 
            this.GridPurIndApp.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GridPurIndApp.ColumnInfo = resources.GetString("GridPurIndApp.ColumnInfo");
            this.GridPurIndApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridPurIndApp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.Location = new System.Drawing.Point(2, 44);
            this.GridPurIndApp.Name = "GridPurIndApp";
            this.GridPurIndApp.Rows.Count = 2;
            this.GridPurIndApp.Rows.DefaultSize = 20;
            this.GridPurIndApp.Size = new System.Drawing.Size(1193, 432);
            this.GridPurIndApp.StyleInfo = resources.GetString("GridPurIndApp.StyleInfo");
            this.GridPurIndApp.TabIndex = 8;
            this.GridPurIndApp.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridPurIndApp_MouseClick);
            // 
            // btnrefresh
            // 
            this.btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.btnrefresh.Location = new System.Drawing.Point(963, 9);
            this.btnrefresh.Name = "btnrefresh";
            this.btnrefresh.Size = new System.Drawing.Size(93, 29);
            this.btnrefresh.TabIndex = 435;
            this.btnrefresh.Text = "Refresh";
            this.btnrefresh.UseVisualStyleBackColor = false;
            this.btnrefresh.Click += new System.EventHandler(this.btnrefresh_Click);
            // 
            // ScheduleApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1200, 483);
            this.Controls.Add(this.btnrefresh);
            this.Controls.Add(this.GridPurIndApp);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ScheduleApproval";
            this.Text = "ScheduleApproval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.ScheduleApproval_FormClosing);
            this.Load += new System.EventHandler(this.ScheduleApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.ScheduleApproval_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GridPurIndApp;
        private System.Windows.Forms.Button btnrefresh;
    }
}