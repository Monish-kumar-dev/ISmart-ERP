namespace  SWOT_MFG

{
    partial class FrmProductionCardReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionCardReport));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.GrdAnne1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label4 = new System.Windows.Forms.Label();
            this.CmbJC = new System.Windows.Forms.ComboBox();
            this.lbls3 = new System.Windows.Forms.Label();
            this.CmbCategory = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAnne1)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(703, 8);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 3;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(703, 39);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(877, 39);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 7;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(788, 8);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(83, 23);
            this.CmbPrint.TabIndex = 4;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(877, 8);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 5;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(457, 15);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(84, 15);
            this.label3.TabIndex = 427;
            this.label3.Text = "Account Year :";
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(551, 14);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(108, 21);
            this.TxtAccountYear.TabIndex = 6;
            this.TxtAccountYear.TabStop = false;
            this.TxtAccountYear.Tag = "";
            // 
            // GrdAnne1
            // 
            this.GrdAnne1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdAnne1.AllowEditing = false;
            this.GrdAnne1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdAnne1.AutoGenerateColumns = false;
            this.GrdAnne1.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdAnne1.BackColor = System.Drawing.Color.Silver;
            this.GrdAnne1.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdAnne1.ColumnInfo = "9,0,0,0,0,105,Columns:";
            this.GrdAnne1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdAnne1.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdAnne1.Location = new System.Drawing.Point(3, 87);
            this.GrdAnne1.Name = "GrdAnne1";
            this.GrdAnne1.NewRowWatermark = "Click to add new row";
            this.GrdAnne1.Rows.Count = 5;
            this.GrdAnne1.Rows.DefaultSize = 19;
            this.GrdAnne1.Rows.Fixed = 5;
            this.GrdAnne1.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdAnne1.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdAnne1.ShowCellLabels = true;
            this.GrdAnne1.ShowCursor = true;
            this.GrdAnne1.Size = new System.Drawing.Size(1343, 469);
            this.GrdAnne1.StyleInfo = resources.GetString("GrdAnne1.StyleInfo");
            this.GrdAnne1.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdAnne1.TabIndex = 430;
            this.GrdAnne1.TabStop = false;
            this.GrdAnne1.Tree.LineColor = System.Drawing.Color.Black;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label4.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label4.Location = new System.Drawing.Point(171, 14);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(46, 15);
            this.label4.TabIndex = 439;
            this.label4.Text = "JC No :";
            // 
            // CmbJC
            // 
            this.CmbJC.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbJC.FormattingEnabled = true;
            this.CmbJC.Location = new System.Drawing.Point(230, 12);
            this.CmbJC.Name = "CmbJC";
            this.CmbJC.Size = new System.Drawing.Size(187, 23);
            this.CmbJC.TabIndex = 1;
            // 
            // lbls3
            // 
            this.lbls3.AutoSize = true;
            this.lbls3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls3.ForeColor = System.Drawing.Color.Blue;
            this.lbls3.Location = new System.Drawing.Point(215, 16);
            this.lbls3.Name = "lbls3";
            this.lbls3.Size = new System.Drawing.Size(12, 15);
            this.lbls3.TabIndex = 455;
            this.lbls3.Text = "*";
            // 
            // CmbCategory
            // 
            this.CmbCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCategory.FormattingEnabled = true;
            this.CmbCategory.Location = new System.Drawing.Point(230, 39);
            this.CmbCategory.Name = "CmbCategory";
            this.CmbCategory.Size = new System.Drawing.Size(187, 23);
            this.CmbCategory.TabIndex = 2;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label2.Location = new System.Drawing.Point(156, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(61, 15);
            this.label2.TabIndex = 457;
            this.label2.Text = "Category :";
            // 
            // FrmProductionCardReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1349, 558);
            this.Controls.Add(this.CmbCategory);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.lbls3);
            this.Controls.Add(this.CmbJC);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.GrdAnne1);
            this.Controls.Add(this.TxtAccountYear);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionCardReport";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Tag = " Production Card Report";
            this.Text = "Production Card Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTrialBalance_FormClosing);
            this.Load += new System.EventHandler(this.FrmAnnexureI_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTrialBalance_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdAnne1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdAnne1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmbJC;
        private System.Windows.Forms.Label lbls3;
        private System.Windows.Forms.ComboBox CmbCategory;
        private System.Windows.Forms.Label label2;

    }
}