namespace SWOT_MFG
{
    partial class PoRateAverage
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PoRateAverage));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtItmName = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFrmdate = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdPo = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPo)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtItmName);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.LblFrmdate);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(907, 94);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(651, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 15;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(464, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 14;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtItmName
            // 
            this.TxtItmName.BackColor = System.Drawing.Color.White;
            this.TxtItmName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItmName.Location = new System.Drawing.Point(160, 54);
            this.TxtItmName.Name = "TxtItmName";
            this.TxtItmName.Size = new System.Drawing.Size(126, 20);
            this.TxtItmName.TabIndex = 13;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Location = new System.Drawing.Point(159, 20);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(126, 20);
            this.TxtLocName.TabIndex = 12;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Location = new System.Drawing.Point(794, 53);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 23);
            this.BtnPrint.TabIndex = 11;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(703, 53);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 10;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.SystemColors.Control;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Location = new System.Drawing.Point(793, 19);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 9;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(703, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 8;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Location = new System.Drawing.Point(506, 23);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(55, 13);
            this.LblToDate.TabIndex = 7;
            this.LblToDate.Text = "To Date  :";
            // 
            // LblFrmdate
            // 
            this.LblFrmdate.AutoSize = true;
            this.LblFrmdate.Location = new System.Drawing.Point(309, 23);
            this.LblFrmdate.Name = "LblFrmdate";
            this.LblFrmdate.Size = new System.Drawing.Size(65, 13);
            this.LblFrmdate.TabIndex = 6;
            this.LblFrmdate.Text = "From Date  :";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Location = new System.Drawing.Point(564, 20);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(103, 20);
            this.TxtToDate.TabIndex = 5;
            this.TxtToDate.TextChanged += new System.EventHandler(this.TxtToDate_TextChanged);
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Location = new System.Drawing.Point(377, 20);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(103, 20);
            this.TxtFromDate.TabIndex = 4;
            this.TxtFromDate.TextChanged += new System.EventHandler(this.TxtFromDate_TextChanged);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(16, 56);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(67, 13);
            this.label2.TabIndex = 3;
            this.label2.Text = "Item Name  :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(26, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(57, 13);
            this.label1.TabIndex = 2;
            this.label1.Text = "Location  :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Location = new System.Drawing.Point(87, 54);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(77, 20);
            this.TxtItemCode.TabIndex = 1;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Location = new System.Drawing.Point(86, 20);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.Size = new System.Drawing.Size(78, 20);
            this.TxtLocCode.TabIndex = 0;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.FlxGrdPo);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 94);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(907, 356);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdPo
            // 
            this.FlxGrdPo.AllowEditing = false;
            this.FlxGrdPo.BackColor = System.Drawing.Color.White;
            this.FlxGrdPo.ColumnInfo = resources.GetString("FlxGrdPo.ColumnInfo");
            this.FlxGrdPo.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdPo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdPo.ForeColor = System.Drawing.Color.Black;
            this.FlxGrdPo.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdPo.Name = "FlxGrdPo";
            this.FlxGrdPo.Rows.DefaultSize = 19;
            this.FlxGrdPo.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Column;
            this.FlxGrdPo.Size = new System.Drawing.Size(901, 337);
            this.FlxGrdPo.StyleInfo = resources.GetString("FlxGrdPo.StyleInfo");
            this.FlxGrdPo.TabIndex = 462;
            // 
            // PoRateAverage
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(907, 450);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "PoRateAverage";
            this.Text = "Purchase Order Average Rate";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PoRateAverage_FormClosing);
            this.Load += new System.EventHandler(this.PoRateAverage_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdPo)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFrmdate;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdPo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtItmName;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
    }
}