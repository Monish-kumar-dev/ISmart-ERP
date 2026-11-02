namespace SWOT_MFG
{
    partial class FrmProductionRevision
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionRevision));
            this.LblSupCode = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.GrdAnne1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label4 = new System.Windows.Forms.Label();
            this.Cmbtype = new System.Windows.Forms.ComboBox();
            this.Btnrefresh = new System.Windows.Forms.Button();
            this.btnHome = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.lbls3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAnne1)).BeginInit();
            this.SuspendLayout();
            // 
            // LblSupCode
            // 
            this.LblSupCode.AutoSize = true;
            this.LblSupCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblSupCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblSupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblSupCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSupCode.Location = new System.Drawing.Point(84, 36);
            this.LblSupCode.Name = "LblSupCode";
            this.LblSupCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblSupCode.Size = new System.Drawing.Size(69, 15);
            this.LblSupCode.TabIndex = 344;
            this.LblSupCode.Text = "Item Code :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(159, 34);
            this.TxtItemCode.MaxLength = 25;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(212, 21);
            this.TxtItemCode.TabIndex = 343;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(370, 34);
            this.TxtItemName.MaxLength = 25;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(239, 21);
            this.TxtItemName.TabIndex = 345;
            this.TxtItemName.Tag = "";
            // 
            // GrdAnne1
            // 
            this.GrdAnne1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdAnne1.AllowEditing = false;
            this.GrdAnne1.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdAnne1.AutoGenerateColumns = false;
            this.GrdAnne1.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdAnne1.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdAnne1.ColumnInfo = "14,0,0,0,0,105,Columns:";
            this.GrdAnne1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdAnne1.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdAnne1.Location = new System.Drawing.Point(1, 68);
            this.GrdAnne1.Name = "GrdAnne1";
            this.GrdAnne1.NewRowWatermark = "Click to add new row";
            this.GrdAnne1.Rows.Count = 3;
            this.GrdAnne1.Rows.DefaultSize = 19;
            this.GrdAnne1.Rows.Fixed = 3;
            this.GrdAnne1.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdAnne1.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdAnne1.ShowCellLabels = true;
            this.GrdAnne1.ShowCursor = true;
            this.GrdAnne1.Size = new System.Drawing.Size(1326, 481);
            this.GrdAnne1.StyleInfo = resources.GetString("GrdAnne1.StyleInfo");
            this.GrdAnne1.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdAnne1.TabIndex = 431;
            this.GrdAnne1.TabStop = false;
            this.GrdAnne1.Tree.LineColor = System.Drawing.Color.Black;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(110, 9);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(39, 15);
            this.label4.TabIndex = 438;
            this.label4.Text = "Type :";
            // 
            // Cmbtype
            // 
            this.Cmbtype.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbtype.FormattingEnabled = true;
            this.Cmbtype.Items.AddRange(new object[] {
            "BOM",
            "FLOW PROCESS",
            "PRODUCTION REVISION"});
            this.Cmbtype.Location = new System.Drawing.Point(159, 7);
            this.Cmbtype.Name = "Cmbtype";
            this.Cmbtype.Size = new System.Drawing.Size(174, 21);
            this.Cmbtype.TabIndex = 437;
            this.Cmbtype.SelectedIndexChanged += new System.EventHandler(this.CmbLedgertype_SelectedIndexChanged);
            this.Cmbtype.TextChanged += new System.EventHandler(this.Cmbtype_TextChanged);
            // 
            // Btnrefresh
            // 
            this.Btnrefresh.BackColor = System.Drawing.SystemColors.Control;
            this.Btnrefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.Btnrefresh.ForeColor = System.Drawing.Color.Black;
            this.Btnrefresh.Location = new System.Drawing.Point(795, 32);
            this.Btnrefresh.Name = "Btnrefresh";
            this.Btnrefresh.Size = new System.Drawing.Size(85, 25);
            this.Btnrefresh.TabIndex = 441;
            this.Btnrefresh.Text = "&Refresh";
            this.Btnrefresh.UseVisualStyleBackColor = false;
            this.Btnrefresh.Click += new System.EventHandler(this.Btnrefresh_Click);
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.SystemColors.Control;
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.ForeColor = System.Drawing.Color.Black;
            this.btnHome.Location = new System.Drawing.Point(668, 32);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(121, 25);
            this.btnHome.TabIndex = 439;
            this.btnHome.Text = "&Process";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(886, 32);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 25);
            this.BtnExport.TabIndex = 440;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // lbls3
            // 
            this.lbls3.AutoSize = true;
            this.lbls3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls3.ForeColor = System.Drawing.Color.Blue;
            this.lbls3.Location = new System.Drawing.Point(339, 9);
            this.lbls3.Name = "lbls3";
            this.lbls3.Size = new System.Drawing.Size(12, 15);
            this.lbls3.TabIndex = 456;
            this.lbls3.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(612, 34);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(12, 15);
            this.label1.TabIndex = 457;
            this.label1.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(11, 36);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(146, 15);
            this.label2.TabIndex = 458;
            this.label2.Text = "Production Schedule No :";
            // 
            // FrmProductionRevision
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1330, 552);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.lbls3);
            this.Controls.Add(this.Btnrefresh);
            this.Controls.Add(this.btnHome);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.Cmbtype);
            this.Controls.Add(this.GrdAnne1);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.LblSupCode);
            this.Controls.Add(this.TxtItemCode);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionRevision";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Production Revision  Report";
            this.Text = "Production Revision ";
            this.Load += new System.EventHandler(this.FrmProductionRevision_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdAnne1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        public System.Windows.Forms.Label LblSupCode;
        public System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.TextBox TxtItemName;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdAnne1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox Cmbtype;
        private System.Windows.Forms.Button Btnrefresh;
        private System.Windows.Forms.Button btnHome;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label lbls3;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.Label label2;
    }
}