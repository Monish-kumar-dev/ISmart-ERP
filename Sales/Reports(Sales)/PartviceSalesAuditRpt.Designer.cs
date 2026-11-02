namespace SWOT_MFG
{
    partial class PartviceSalesAuditRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PartviceSalesAuditRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LBLPART = new System.Windows.Forms.Label();
            this.lbllocation = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrm = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFromDte = new System.Windows.Forms.TextBox();
            this.LblPartN = new System.Windows.Forms.Label();
            this.TxtPartCo = new System.Windows.Forms.TextBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.lblLoc = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdPart = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPart)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.LBLPART);
            this.groupBox1.Controls.Add(this.lbllocation);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.LblFrm);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFromDte);
            this.groupBox1.Controls.Add(this.LblPartN);
            this.groupBox1.Controls.Add(this.TxtPartCo);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this.lblLoc);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1028, 97);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LBLPART
            // 
            this.LBLPART.AutoSize = true;
            this.LBLPART.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LBLPART.ForeColor = System.Drawing.Color.Blue;
            this.LBLPART.Location = new System.Drawing.Point(402, 56);
            this.LBLPART.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.LBLPART.Name = "LBLPART";
            this.LBLPART.Size = new System.Drawing.Size(55, 15);
            this.LBLPART.TabIndex = 472;
            this.LBLPART.Text = "Press F1";
            this.LBLPART.Visible = false;
            // 
            // lbllocation
            // 
            this.lbllocation.AutoSize = true;
            this.lbllocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbllocation.ForeColor = System.Drawing.Color.Blue;
            this.lbllocation.Location = new System.Drawing.Point(402, 25);
            this.lbllocation.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.lbllocation.Name = "lbllocation";
            this.lbllocation.Size = new System.Drawing.Size(55, 15);
            this.lbllocation.TabIndex = 471;
            this.lbllocation.Text = "Press F1";
            this.lbllocation.Visible = false;
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Location = new System.Drawing.Point(210, 56);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.ReadOnly = true;
            this.TxtPartName.Size = new System.Drawing.Size(188, 20);
            this.TxtPartName.TabIndex = 14;
            this.TxtPartName.Leave += new System.EventHandler(this.TxtPartName_Leave);
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Location = new System.Drawing.Point(210, 25);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(188, 20);
            this.TxtLocName.TabIndex = 13;
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnPrint.Location = new System.Drawing.Point(938, 56);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 23);
            this.BtnPrint.TabIndex = 12;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnExport.Location = new System.Drawing.Point(845, 56);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 11;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnRefresh.Location = new System.Drawing.Point(936, 25);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 10;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnProcess.Location = new System.Drawing.Point(845, 25);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 9;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(625, 25);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 1;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(790, 25);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 8;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblTo.Location = new System.Drawing.Point(646, 25);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(59, 15);
            this.LblTo.TabIndex = 7;
            this.LblTo.Text = "To Date  :";
            // 
            // LblFrm
            // 
            this.LblFrm.AutoSize = true;
            this.LblFrm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblFrm.Location = new System.Drawing.Point(464, 25);
            this.LblFrm.Name = "LblFrm";
            this.LblFrm.Size = new System.Drawing.Size(74, 15);
            this.LblFrm.TabIndex = 6;
            this.LblFrm.Text = "From Date  :";
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(709, 25);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 20);
            this.TxtTo.TabIndex = 5;
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFromDte
            // 
            this.TxtFromDte.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDte.Location = new System.Drawing.Point(542, 25);
            this.TxtFromDte.Name = "TxtFromDte";
            this.TxtFromDte.Size = new System.Drawing.Size(100, 20);
            this.TxtFromDte.TabIndex = 4;
            this.TxtFromDte.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDte_KeyPress);
            // 
            // LblPartN
            // 
            this.LblPartN.AutoSize = true;
            this.LblPartN.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.LblPartN.Location = new System.Drawing.Point(24, 56);
            this.LblPartN.Name = "LblPartN";
            this.LblPartN.Size = new System.Drawing.Size(70, 15);
            this.LblPartN.TabIndex = 3;
            this.LblPartN.Text = "Part Code  :";
            // 
            // TxtPartCo
            // 
            this.TxtPartCo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPartCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCo.Location = new System.Drawing.Point(97, 56);
            this.TxtPartCo.Name = "TxtPartCo";
            this.TxtPartCo.ReadOnly = true;
            this.TxtPartCo.Size = new System.Drawing.Size(114, 20);
            this.TxtPartCo.TabIndex = 2;
            this.TxtPartCo.DoubleClick += new System.EventHandler(this.TxtPartCo_DoubleClick);
            this.TxtPartCo.Enter += new System.EventHandler(this.TxtPartCo_Enter);
            this.TxtPartCo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCo_KeyDown);
            this.TxtPartCo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCo_KeyPress);
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Location = new System.Drawing.Point(96, 25);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.Size = new System.Drawing.Size(115, 20);
            this.TxtLocCode.TabIndex = 1;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // lblLoc
            // 
            this.lblLoc.AutoSize = true;
            this.lblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.lblLoc.Location = new System.Drawing.Point(2, 25);
            this.lblLoc.Name = "lblLoc";
            this.lblLoc.Size = new System.Drawing.Size(92, 15);
            this.lblLoc.TabIndex = 0;
            this.lblLoc.Text = "Location Code :";
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdPart);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 97);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1028, 341);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdPart
            // 
            this.FlxGrdPart.AllowEditing = false;
            this.FlxGrdPart.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.FlxGrdPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.FlxGrdPart.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdPart.AutoResize = true;
            this.FlxGrdPart.BackColor = System.Drawing.Color.White;
            this.FlxGrdPart.ColumnInfo = resources.GetString("FlxGrdPart.ColumnInfo");
            this.FlxGrdPart.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdPart.ForeColor = System.Drawing.Color.Black;
            this.FlxGrdPart.Location = new System.Drawing.Point(6, 19);
            this.FlxGrdPart.Name = "FlxGrdPart";
            this.FlxGrdPart.Rows.Count = 1;
            this.FlxGrdPart.Rows.DefaultSize = 20;
            this.FlxGrdPart.Size = new System.Drawing.Size(1010, 307);
            this.FlxGrdPart.StyleInfo = resources.GetString("FlxGrdPart.StyleInfo");
            this.FlxGrdPart.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdPart.TabIndex = 124141;
            // 
            // PartviceSalesAuditRpt
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1028, 438);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PartviceSalesAuditRpt";
            this.Tag = "Part Wise Sales Audit Report";
            this.Text = "Part Wise Sales Audit ";
            this.Load += new System.EventHandler(this.PartviceSalesAuditRpt_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPart)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrm;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFromDte;
        private System.Windows.Forms.Label LblPartN;
        private System.Windows.Forms.TextBox TxtPartCo;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label lblLoc;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtLocName;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdPart;
        private System.Windows.Forms.Label LBLPART;
        private System.Windows.Forms.Label lbllocation;
    }
}