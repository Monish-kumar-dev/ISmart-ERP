namespace SWOT_MFG
{
    partial class FrmCostcenteVsExpenseMap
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCostcenteVsExpenseMap));
            this.ChkAssigned = new System.Windows.Forms.RadioButton();
            this.ChkUnAssigned = new System.Windows.Forms.RadioButton();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdCostCenterVsExpenseMap = new C1.Win.C1FlexGrid.C1FlexGrid();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenterVsExpenseMap)).BeginInit();
            this.SuspendLayout();
            // 
            // ChkAssigned
            // 
            this.ChkAssigned.AutoSize = true;
            this.ChkAssigned.Location = new System.Drawing.Point(172, 19);
            this.ChkAssigned.Name = "ChkAssigned";
            this.ChkAssigned.Size = new System.Drawing.Size(75, 19);
            this.ChkAssigned.TabIndex = 0;
            this.ChkAssigned.TabStop = true;
            this.ChkAssigned.Tag = "";
            this.ChkAssigned.Text = "Assigned";
            this.ChkAssigned.UseVisualStyleBackColor = true;
            this.ChkAssigned.CheckedChanged += new System.EventHandler(this.ChkAssigned_CheckedChanged);
            // 
            // ChkUnAssigned
            // 
            this.ChkUnAssigned.AutoSize = true;
            this.ChkUnAssigned.Location = new System.Drawing.Point(309, 19);
            this.ChkUnAssigned.Name = "ChkUnAssigned";
            this.ChkUnAssigned.Size = new System.Drawing.Size(91, 19);
            this.ChkUnAssigned.TabIndex = 1;
            this.ChkUnAssigned.TabStop = true;
            this.ChkUnAssigned.Text = "UnAssigned";
            this.ChkUnAssigned.UseVisualStyleBackColor = true;
            this.ChkUnAssigned.CheckedChanged += new System.EventHandler(this.ChkUnAssigned_CheckedChanged);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnSubmit.Location = new System.Drawing.Point(210, 445);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 10;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnCancel.Location = new System.Drawing.Point(288, 445);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 11;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdCostCenterVsExpenseMap
            // 
            this.GrdCostCenterVsExpenseMap.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdCostCenterVsExpenseMap.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdCostCenterVsExpenseMap.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdCostCenterVsExpenseMap.ColumnInfo = resources.GetString("GrdCostCenterVsExpenseMap.ColumnInfo");
            this.GrdCostCenterVsExpenseMap.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCostCenterVsExpenseMap.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdCostCenterVsExpenseMap.IgnoreDiacritics = true;
            this.GrdCostCenterVsExpenseMap.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdCostCenterVsExpenseMap.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdCostCenterVsExpenseMap.Location = new System.Drawing.Point(6, 47);
            this.GrdCostCenterVsExpenseMap.Name = "GrdCostCenterVsExpenseMap";
            this.GrdCostCenterVsExpenseMap.Rows.Count = 2;
            this.GrdCostCenterVsExpenseMap.Rows.DefaultSize = 20;
            this.GrdCostCenterVsExpenseMap.Size = new System.Drawing.Size(554, 393);
            this.GrdCostCenterVsExpenseMap.StyleInfo = resources.GetString("GrdCostCenterVsExpenseMap.StyleInfo");
            this.GrdCostCenterVsExpenseMap.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdCostCenterVsExpenseMap.TabIndex = 12;
            this.GrdCostCenterVsExpenseMap.Tag = "OS";
            this.GrdCostCenterVsExpenseMap.Click += new System.EventHandler(this.GrdCostCenterVsExpenseMap_Click);
            // 
            // FrmCostcenteVsExpenseMap
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(572, 481);
            this.Controls.Add(this.GrdCostCenterVsExpenseMap);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.ChkUnAssigned);
            this.Controls.Add(this.ChkAssigned);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCostcenteVsExpenseMap";
            this.Text = "Costcenter Vs Expense";
            this.Activated += new System.EventHandler(this.FrmCostcenteVsExpenseMap_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCostcenteVsExpenseMap_FormClosing);
            this.Load += new System.EventHandler(this.FrmCostcenteVsExpenseMap_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostCenterVsExpenseMap)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.RadioButton ChkAssigned;
        private System.Windows.Forms.RadioButton ChkUnAssigned;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCostCenterVsExpenseMap;
    }
}