namespace SWOT_MFG
{
    partial class FrmInhousePpmRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInhousePpmRpt));
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridInhouse = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExportTo = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartCo = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridInhouse)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridInhouse);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 94);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(901, 366);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridInhouse
            // 
            this.GridInhouse.AllowEditing = false;
            this.GridInhouse.BackColor = System.Drawing.Color.White;
            this.GridInhouse.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GridInhouse.ColumnInfo = resources.GetString("GridInhouse.ColumnInfo");
            this.GridInhouse.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridInhouse.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridInhouse.ForeColor = System.Drawing.Color.Black;
            this.GridInhouse.Location = new System.Drawing.Point(3, 16);
            this.GridInhouse.Name = "GridInhouse";
            this.GridInhouse.Rows.Count = 1;
            this.GridInhouse.Rows.DefaultSize = 20;
            this.GridInhouse.Size = new System.Drawing.Size(895, 347);
            this.GridInhouse.StyleInfo = resources.GetString("GridInhouse.StyleInfo");
            this.GridInhouse.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GridInhouse.TabIndex = 445;
            this.GridInhouse.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridInhouse_KeyDown);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExportTo);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtPartCo);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(901, 94);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(34, 57);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 13);
            this.label2.TabIndex = 16;
            this.label2.Text = "Part Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(539, 23);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(52, 13);
            this.label4.TabIndex = 15;
            this.label4.Text = "To Date :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(367, 23);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(62, 13);
            this.label3.TabIndex = 14;
            this.label3.Text = "From Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(13, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(82, 13);
            this.label1.TabIndex = 12;
            this.label1.Text = "Location Code :";
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.SteelBlue;
            this.BtnPrint.Location = new System.Drawing.Point(794, 49);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(93, 23);
            this.BtnPrint.TabIndex = 11;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExportTo
            // 
            this.BtnExportTo.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExportTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExportTo.ForeColor = System.Drawing.Color.SteelBlue;
            this.BtnExportTo.Location = new System.Drawing.Point(695, 49);
            this.BtnExportTo.Name = "BtnExportTo";
            this.BtnExportTo.Size = new System.Drawing.Size(93, 23);
            this.BtnExportTo.TabIndex = 10;
            this.BtnExportTo.Text = "Export &To";
            this.BtnExportTo.UseVisualStyleBackColor = true;
            this.BtnExportTo.Click += new System.EventHandler(this.BtnExportTo_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.SteelBlue;
            this.BtnRefresh.Location = new System.Drawing.Point(794, 20);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(93, 23);
            this.BtnRefresh.TabIndex = 9;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.SteelBlue;
            this.BtnProcess.Location = new System.Drawing.Point(695, 20);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 23);
            this.BtnProcess.TabIndex = 8;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(669, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 7;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(513, 21);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 6;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.ControlLight;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Enabled = false;
            this.TxtTo.Location = new System.Drawing.Point(593, 20);
            this.TxtTo.Multiline = true;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(94, 20);
            this.TxtTo.TabIndex = 5;
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.ControlLight;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Enabled = false;
            this.TxtFrom.Location = new System.Drawing.Point(435, 21);
            this.TxtFrom.Multiline = true;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(96, 20);
            this.TxtFrom.TabIndex = 4;
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.SystemColors.ControlLight;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Enabled = false;
            this.TxtPartName.Location = new System.Drawing.Point(187, 55);
            this.TxtPartName.Multiline = true;
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.Size = new System.Drawing.Size(169, 20);
            this.TxtPartName.TabIndex = 3;
            // 
            // TxtPartCo
            // 
            this.TxtPartCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCo.Location = new System.Drawing.Point(101, 55);
            this.TxtPartCo.Multiline = true;
            this.TxtPartCo.Name = "TxtPartCo";
            this.TxtPartCo.Size = new System.Drawing.Size(91, 20);
            this.TxtPartCo.TabIndex = 2;
            this.TxtPartCo.DoubleClick += new System.EventHandler(this.TxtPartCo_DoubleClick);
            this.TxtPartCo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCo_KeyDown);
            this.TxtPartCo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCo_KeyPress);
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.SystemColors.ControlLight;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Location = new System.Drawing.Point(187, 19);
            this.TxtLocName.Multiline = true;
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(169, 20);
            this.TxtLocName.TabIndex = 1;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Location = new System.Drawing.Point(101, 19);
            this.TxtLocCode.Multiline = true;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(91, 20);
            this.TxtLocCode.TabIndex = 0;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // FrmInhousePpmRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(901, 460);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInhousePpmRpt";
            this.Text = "Inhouse PPM ";
            this.Load += new System.EventHandler(this.FrmInhousePpmRpt_Load);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridInhouse)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtPartCo;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExportTo;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private C1.Win.C1FlexGrid.C1FlexGrid GridInhouse;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
    }
}