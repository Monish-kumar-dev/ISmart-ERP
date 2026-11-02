namespace SWOT_MFG
{
    partial class SCOutwardGST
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SCOutwardGST));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtGrnDt = new System.Windows.Forms.TextBox();
            this.TxtsubCo = new System.Windows.Forms.TextBox();
            this.TxtItemCo = new System.Windows.Forms.TextBox();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdGstOut = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdGstOut)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.TxtSubName);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtGrnDt);
            this.groupBox1.Controls.Add(this.TxtsubCo);
            this.groupBox1.Controls.Add(this.TxtItemCo);
            this.groupBox1.Controls.Add(this.TxtGrnNo);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1110, 106);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = " ";
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Location = new System.Drawing.Point(822, 57);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 23);
            this.BtnPrint.TabIndex = 18;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(737, 56);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 17;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Location = new System.Drawing.Point(821, 24);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 16;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(737, 24);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 15;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(562, 21);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(55, 13);
            this.label5.TabIndex = 14;
            this.label5.Text = "To Date  :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(376, 21);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(62, 13);
            this.label4.TabIndex = 13;
            this.label4.Text = "From Date :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(16, 81);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(109, 13);
            this.label3.TabIndex = 12;
            this.label3.Text = "SubContractor Code :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(63, 52);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(61, 13);
            this.label2.TabIndex = 11;
            this.label2.Text = "Item Code :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(67, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 13);
            this.label1.TabIndex = 10;
            this.label1.Text = "Grn Code :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(704, 18);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(17, 20);
            this.DTP2.TabIndex = 9;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(525, 18);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(17, 20);
            this.DTP1.TabIndex = 8;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(621, 18);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 20);
            this.TxtTo.TabIndex = 7;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(442, 18);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(100, 20);
            this.TxtFrom.TabIndex = 19;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // TxtSubName
            // 
            this.TxtSubName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubName.Location = new System.Drawing.Point(227, 80);
            this.TxtSubName.Name = "TxtSubName";
            this.TxtSubName.ReadOnly = true;
            this.TxtSubName.Size = new System.Drawing.Size(123, 20);
            this.TxtSubName.TabIndex = 5;
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(226, 50);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(124, 20);
            this.TxtItemName.TabIndex = 4;
            // 
            // TxtGrnDt
            // 
            this.TxtGrnDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnDt.Location = new System.Drawing.Point(227, 19);
            this.TxtGrnDt.Name = "TxtGrnDt";
            this.TxtGrnDt.ReadOnly = true;
            this.TxtGrnDt.Size = new System.Drawing.Size(123, 20);
            this.TxtGrnDt.TabIndex = 3;
            // 
            // TxtsubCo
            // 
            this.TxtsubCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsubCo.Location = new System.Drawing.Point(128, 80);
            this.TxtsubCo.Name = "TxtsubCo";
            this.TxtsubCo.Size = new System.Drawing.Size(100, 20);
            this.TxtsubCo.TabIndex = 2;
            this.TxtsubCo.DoubleClick += new System.EventHandler(this.TxtsubCo_DoubleClick);
            this.TxtsubCo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsubCo_KeyDown);
            this.TxtsubCo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsubCo_KeyPress);
            // 
            // TxtItemCo
            // 
            this.TxtItemCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCo.Location = new System.Drawing.Point(128, 50);
            this.TxtItemCo.Name = "TxtItemCo";
            this.TxtItemCo.Size = new System.Drawing.Size(100, 20);
            this.TxtItemCo.TabIndex = 1;
            this.TxtItemCo.DoubleClick += new System.EventHandler(this.TxtItemCo_DoubleClick);
            this.TxtItemCo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCo_KeyDown);
            this.TxtItemCo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCo_KeyPress);
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Location = new System.Drawing.Point(128, 19);
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.Size = new System.Drawing.Size(100, 20);
            this.TxtGrnNo.TabIndex = 0;
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdGstOut);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 106);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1110, 326);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = " ";
            // 
            // FlxGrdGstOut
            // 
            this.FlxGrdGstOut.BackColor = System.Drawing.Color.White;
            this.FlxGrdGstOut.BackColorAlternate = System.Drawing.Color.White;
            this.FlxGrdGstOut.BackColorBkg = System.Drawing.Color.Ivory;
            this.FlxGrdGstOut.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.FlxGrdGstOut.BackColorSel = System.Drawing.Color.Wheat;
            this.FlxGrdGstOut.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.FlxGrdGstOut.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdGstOut.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdGstOut.ForeColor = System.Drawing.Color.Black;
            this.FlxGrdGstOut.ForeColorFixed = System.Drawing.Color.Black;
            this.FlxGrdGstOut.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.FlxGrdGstOut.GridColor = System.Drawing.Color.Wheat;
            this.FlxGrdGstOut.GridColorFixed = System.Drawing.Color.Black;
            this.FlxGrdGstOut.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdGstOut.Name = "FlxGrdGstOut";
            this.FlxGrdGstOut.NodeClosedPicture = null;
            this.FlxGrdGstOut.NodeOpenPicture = null;
            this.FlxGrdGstOut.OutlineCol = -1;
            this.FlxGrdGstOut.Size = new System.Drawing.Size(1104, 307);
            this.FlxGrdGstOut.StyleInfo = resources.GetString("FlxGrdGstOut.StyleInfo");
            this.FlxGrdGstOut.TabIndex = 457;
            this.FlxGrdGstOut.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // SCOutwardGST
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1110, 432);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "SCOutwardGST";
            this.Text = "SC_OutwardGST Filing";
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdGstOut)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtGrnDt;
        private System.Windows.Forms.TextBox TxtsubCo;
        private System.Windows.Forms.TextBox TxtItemCo;
        private System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdGstOut;
    }
}