namespace SWOT_MFG
{
    partial class FrmNotification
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmNotification));
            this.FlexGridSupSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGridSupSch)).BeginInit();
            this.SuspendLayout();
            // 
            // FlexGridSupSch
            // 
            this.FlexGridSupSch.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexGridSupSch.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGridSupSch.ColumnInfo = resources.GetString("FlexGridSupSch.ColumnInfo");
            this.FlexGridSupSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGridSupSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlexGridSupSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGridSupSch.Location = new System.Drawing.Point(12, 22);
            this.FlexGridSupSch.Name = "FlexGridSupSch";
            this.FlexGridSupSch.Rows.Count = 2;
            this.FlexGridSupSch.Rows.DefaultSize = 20;
            this.FlexGridSupSch.Rows.MaxSize = 40;
            this.FlexGridSupSch.Rows.MinSize = 20;
            this.FlexGridSupSch.Size = new System.Drawing.Size(735, 443);
            this.FlexGridSupSch.StyleInfo = resources.GetString("FlexGridSupSch.StyleInfo");
            this.FlexGridSupSch.TabIndex = 6;
            this.FlexGridSupSch.CellChecked += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlexGridSupSch_CellChecked);
            this.FlexGridSupSch.Click += new System.EventHandler(this.FlexGridSupSch_Click);
            this.FlexGridSupSch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexGridSupSch_KeyDown);
            this.FlexGridSupSch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexGridSupSch_MouseClick);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(444, 448);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 30);
            this.BtnSubmit.TabIndex = 206;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Visible = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FrmNotification
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(758, 472);
            this.Controls.Add(this.FlexGridSupSch);
            this.Controls.Add(this.BtnSubmit);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmNotification";
            this.Tag = "Notification";
            this.Text = "Notification";
            this.Load += new System.EventHandler(this.FrmDocTypeRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGridSupSch)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlexGridSupSch;
        private System.Windows.Forms.Button BtnSubmit;


    }
}