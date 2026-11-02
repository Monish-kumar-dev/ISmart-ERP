namespace SWOT_MFG
{
    partial class ScheduleAmendmentApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ScheduleAmendmentApproval));
            this.GridPurIndApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CboType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnRefresh = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).BeginInit();
            this.SuspendLayout();
            // 
            // GridPurIndApp
            // 
            this.GridPurIndApp.ColumnInfo = resources.GetString("GridPurIndApp.ColumnInfo");
            this.GridPurIndApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridPurIndApp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridPurIndApp.Location = new System.Drawing.Point(4, 40);
            this.GridPurIndApp.Name = "GridPurIndApp";
            this.GridPurIndApp.Rows.Count = 2;
            this.GridPurIndApp.Rows.DefaultSize = 20;
            this.GridPurIndApp.Size = new System.Drawing.Size(1135, 417);
            this.GridPurIndApp.StyleInfo = resources.GetString("GridPurIndApp.StyleInfo");
            this.GridPurIndApp.TabIndex = 9;
            this.GridPurIndApp.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridPurIndApp_MouseClick);
            // 
            // CboType
            // 
            this.CboType.FormattingEnabled = true;
            this.CboType.Items.AddRange(new object[] {
            "Select",
            "Schedule",
            "Schedule Amendment"});
            this.CboType.Location = new System.Drawing.Point(284, 12);
            this.CboType.Name = "CboType";
            this.CboType.Size = new System.Drawing.Size(175, 21);
            this.CboType.TabIndex = 440;
            this.CboType.SelectedIndexChanged += new System.EventHandler(this.CboType_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.Control;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(244, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 439;
            this.label1.Text = "Type :";
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(958, 7);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(93, 29);
            this.BtnRefresh.TabIndex = 441;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // ScheduleAmendmentApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1146, 460);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.CboType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.GridPurIndApp);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ScheduleAmendmentApproval";
            this.Text = "Schedule and Amendment Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.ScheduleAmendmentApproval_FormClosing);
            this.Load += new System.EventHandler(this.ScheduleAmendmentApproval_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.ScheduleAmendmentApproval_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridPurIndApp)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GridPurIndApp;
        private System.Windows.Forms.ComboBox CboType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnRefresh;
    }
}