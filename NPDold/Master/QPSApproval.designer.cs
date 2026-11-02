namespace SWOT_MFG
{
    partial class QPSApproval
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(QPSApproval));
            this.GridWOApp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GridWOApp)).BeginInit();
            this.GrpBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // GridWOApp
            // 
            this.GridWOApp.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.GridWOApp.ColumnInfo = resources.GetString("GridWOApp.ColumnInfo");
            this.GridWOApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridWOApp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridWOApp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GridWOApp.Location = new System.Drawing.Point(14, 38);
            this.GridWOApp.Name = "GridWOApp";
            this.GridWOApp.Rows.Count = 2;
            this.GridWOApp.Rows.DefaultSize = 20;
            this.GridWOApp.Size = new System.Drawing.Size(1160, 510);
            this.GridWOApp.StyleInfo = resources.GetString("GridWOApp.StyleInfo");
            this.GridWOApp.TabIndex = 6;
            this.GridWOApp.Click += new System.EventHandler(this.GridWOApp_Click);
            this.GridWOApp.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GridWOApp_MouseClick);
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.button1);
            this.GrpBox2.Location = new System.Drawing.Point(-5, -6);
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.Size = new System.Drawing.Size(1187, 556);
            this.GrpBox2.TabIndex = 11;
            this.GrpBox2.TabStop = false;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1071, 7);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(108, 33);
            this.button1.TabIndex = 434;
            this.button1.Text = "Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // QPSApproval
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1183, 557);
            this.Controls.Add(this.GridWOApp);
            this.Controls.Add(this.GrpBox2);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "QPSApproval";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Tag = "QPS Approval";
            this.Text = "QPS Approval";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.WorkOrderAcceptance_FormClosing);
            this.Load += new System.EventHandler(this.WorkOrderAcceptance_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.WorkOrderAcceptance_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GridWOApp)).EndInit();
            this.GrpBox2.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GridWOApp;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Button button1;
    }
}