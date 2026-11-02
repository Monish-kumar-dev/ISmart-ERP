namespace SWOT_MFG
{
    partial class FrmTentativeSchRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTentativeSchRpt));
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridTentative = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.Txtyear = new System.Windows.Forms.TextBox();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRfs = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtPartCode = new System.Windows.Forms.TextBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridTentative)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.GridTentative);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 94);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(927, 365);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridTentative
            // 
            this.GridTentative.AllowEditing = false;
            this.GridTentative.BackColor = System.Drawing.Color.White;
            this.GridTentative.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GridTentative.ColumnInfo = resources.GetString("GridTentative.ColumnInfo");
            this.GridTentative.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridTentative.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridTentative.ForeColor = System.Drawing.Color.Black;
            this.GridTentative.Location = new System.Drawing.Point(3, 16);
            this.GridTentative.Name = "GridTentative";
            this.GridTentative.Rows.Count = 1;
            this.GridTentative.Rows.DefaultSize = 20;
            this.GridTentative.Size = new System.Drawing.Size(921, 346);
            this.GridTentative.StyleInfo = resources.GetString("GridTentative.StyleInfo");
            this.GridTentative.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GridTentative.TabIndex = 445;
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.Txtyear);
            this.groupBox1.Controls.Add(this.BtnPrnt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRfs);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtPartCode);
            this.groupBox1.Controls.Add(this.TxtCustName);
            this.groupBox1.Controls.Add(this.TxtCustCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(927, 94);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.Color.Navy;
            this.label5.Location = new System.Drawing.Point(23, 15);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(82, 13);
            this.label5.TabIndex = 16;
            this.label5.Text = "Location Code :";
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Location = new System.Drawing.Point(190, 12);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(188, 20);
            this.TxtLocName.TabIndex = 15;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Location = new System.Drawing.Point(110, 12);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(82, 20);
            this.TxtLocCode.TabIndex = 14;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Navy;
            this.label4.Location = new System.Drawing.Point(418, 24);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(35, 13);
            this.label4.TabIndex = 13;
            this.label4.Text = "Year :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.Navy;
            this.label3.Location = new System.Drawing.Point(541, 24);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(43, 13);
            this.label3.TabIndex = 12;
            this.label3.Text = "Month :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.CmbMonth.Location = new System.Drawing.Point(584, 20);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(72, 21);
            this.CmbMonth.TabIndex = 11;
            // 
            // Txtyear
            // 
            this.Txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtyear.Location = new System.Drawing.Point(455, 21);
            this.Txtyear.Name = "Txtyear";
            this.Txtyear.Size = new System.Drawing.Size(72, 20);
            this.Txtyear.TabIndex = 10;
            this.Txtyear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Txtyear_KeyPress);
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrnt.ForeColor = System.Drawing.Color.Navy;
            this.BtnPrnt.Location = new System.Drawing.Point(829, 47);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(86, 23);
            this.BtnPrnt.TabIndex = 9;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = true;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Navy;
            this.BtnExport.Location = new System.Drawing.Point(829, 17);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(86, 23);
            this.BtnExport.TabIndex = 8;
            this.BtnExport.Text = "Export &To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRfs
            // 
            this.BtnRfs.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRfs.ForeColor = System.Drawing.Color.Navy;
            this.BtnRfs.Location = new System.Drawing.Point(728, 47);
            this.BtnRfs.Name = "BtnRfs";
            this.BtnRfs.Size = new System.Drawing.Size(86, 23);
            this.BtnRfs.TabIndex = 7;
            this.BtnRfs.Text = "&Refresh";
            this.BtnRfs.UseVisualStyleBackColor = true;
            this.BtnRfs.Click += new System.EventHandler(this.BtnRfs_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.ForeColor = System.Drawing.Color.Navy;
            this.BtnProcess.Location = new System.Drawing.Point(728, 17);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(86, 23);
            this.BtnProcess.TabIndex = 6;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.ForeColor = System.Drawing.Color.Navy;
            this.label2.Location = new System.Drawing.Point(45, 67);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 13);
            this.label2.TabIndex = 5;
            this.label2.Text = "Part Code :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Navy;
            this.label1.Location = new System.Drawing.Point(20, 40);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(85, 13);
            this.label1.TabIndex = 4;
            this.label1.Text = "Customer Code :";
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Enabled = false;
            this.TxtPartName.Location = new System.Drawing.Point(190, 65);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.Size = new System.Drawing.Size(188, 20);
            this.TxtPartName.TabIndex = 3;
            // 
            // TxtPartCode
            // 
            this.TxtPartCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCode.Location = new System.Drawing.Point(110, 65);
            this.TxtPartCode.Name = "TxtPartCode";
            this.TxtPartCode.Size = new System.Drawing.Size(82, 20);
            this.TxtPartCode.TabIndex = 2;
            this.TxtPartCode.DoubleClick += new System.EventHandler(this.TxtPartCode_DoubleClick);
            this.TxtPartCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCode_KeyDown);
            this.TxtPartCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCode_KeyPress);
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Location = new System.Drawing.Point(190, 38);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(188, 20);
            this.TxtCustName.TabIndex = 1;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Location = new System.Drawing.Point(110, 38);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(82, 20);
            this.TxtCustCode.TabIndex = 0;
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            // 
            // FrmTentativeSchRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(927, 459);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.ForeColor = System.Drawing.Color.Blue;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTentativeSchRpt";
            this.Text = "Tentative Schedule ";
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridTentative)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.TextBox TxtPartCode;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRfs;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox Txtyear;
        private C1.Win.C1FlexGrid.C1FlexGrid GridTentative;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtLocCode;
    }
}