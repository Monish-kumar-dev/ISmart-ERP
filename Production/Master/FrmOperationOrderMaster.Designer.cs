namespace SWOT_MFG
{
    partial class FrmOperationOrderMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOperationOrderMaster));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrdOprOrder = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbCntrl = new System.Windows.Forms.TabControl();
            this.TabPg1 = new System.Windows.Forms.TabPage();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOprOrder)).BeginInit();
            this.TbCntrl.SuspendLayout();
            this.TabPg1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.GrdOprOrder);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(560, 344);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            this.BtnCancel.ForeColor = System.Drawing.Color.Blue;
            this.BtnCancel.Location = new System.Drawing.Point(277, 303);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 23);
            this.BtnCancel.TabIndex = 383;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.BtnSubmit.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            this.BtnSubmit.ForeColor = System.Drawing.Color.Blue;
            this.BtnSubmit.Location = new System.Drawing.Point(194, 304);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 23);
            this.BtnSubmit.TabIndex = 382;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrdOprOrder
            // 
            this.GrdOprOrder.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdOprOrder.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdOprOrder.AutoGenerateColumns = false;
            this.GrdOprOrder.ColumnInfo = resources.GetString("GrdOprOrder.ColumnInfo");
            this.GrdOprOrder.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdOprOrder.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdOprOrder.Location = new System.Drawing.Point(36, 30);
            this.GrdOprOrder.Name = "GrdOprOrder";
            this.GrdOprOrder.Rows.Count = 2;
            this.GrdOprOrder.Rows.DefaultSize = 20;
            this.GrdOprOrder.ShowCursor = true;
            this.GrdOprOrder.Size = new System.Drawing.Size(499, 263);
            this.GrdOprOrder.StyleInfo = resources.GetString("GrdOprOrder.StyleInfo");
            this.GrdOprOrder.TabIndex = 381;
            this.GrdOprOrder.TabStop = false;
            this.GrdOprOrder.Tag = "SOO";
            this.GrdOprOrder.DoubleClick += new System.EventHandler(this.GrdOprOrder_DoubleClick);
            this.GrdOprOrder.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdOprOrder_KeyDown);
            this.GrdOprOrder.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdOprOrder_KeyPress);
            // 
            // TbCntrl
            // 
            this.TbCntrl.Controls.Add(this.TabPg1);
            this.TbCntrl.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCntrl.Location = new System.Drawing.Point(0, 0);
            this.TbCntrl.Name = "TbCntrl";
            this.TbCntrl.SelectedIndex = 0;
            this.TbCntrl.Size = new System.Drawing.Size(574, 376);
            this.TbCntrl.TabIndex = 382;
            this.TbCntrl.SelectedIndexChanged += new System.EventHandler(this.TbCntrl_SelectedIndexChanged);
            // 
            // TabPg1
            // 
            this.TabPg1.Controls.Add(this.groupBox1);
            this.TabPg1.Location = new System.Drawing.Point(4, 22);
            this.TabPg1.Name = "TabPg1";
            this.TabPg1.Padding = new System.Windows.Forms.Padding(3);
            this.TabPg1.Size = new System.Drawing.Size(566, 350);
            this.TabPg1.TabIndex = 0;
            this.TabPg1.Text = "Add";
            this.TabPg1.UseVisualStyleBackColor = true;
            // 
            // FrmOperationOrderMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(574, 376);
            this.Controls.Add(this.TbCntrl);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOperationOrderMaster";
            this.Tag = "Operation Order";
            this.Text = "Operation Order ";
            this.Load += new System.EventHandler(this.FrmOperationOrderMaster_Load);
            this.groupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdOprOrder)).EndInit();
            this.TbCntrl.ResumeLayout(false);
            this.TabPg1.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdOprOrder;
        private System.Windows.Forms.TabControl TbCntrl;
        private System.Windows.Forms.TabPage TabPg1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
    }
}