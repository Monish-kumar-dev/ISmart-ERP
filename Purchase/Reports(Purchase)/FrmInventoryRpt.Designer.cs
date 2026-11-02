namespace SWOT_MFG
{
    partial class FrmInventoryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmInventoryRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtSubGroupName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtSubGroupCode = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.TxtMainGroupCode = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtMainGpName = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtMainGroupCodeS = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridIndent = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridIndent)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtSubGroupName);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtSubGroupCode);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.TxtMainGroupCode);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtMainGpName);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.TxtMainGroupCodeS);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1076, 93);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // TxtSubGroupName
            // 
            this.TxtSubGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSubGroupName.Location = new System.Drawing.Point(213, 65);
            this.TxtSubGroupName.Name = "TxtSubGroupName";
            this.TxtSubGroupName.Size = new System.Drawing.Size(223, 21);
            this.TxtSubGroupName.TabIndex = 21;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label6.Location = new System.Drawing.Point(20, 67);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(72, 15);
            this.label6.TabIndex = 20;
            this.label6.Text = "Sub Group :";
            // 
            // TxtSubGroupCode
            // 
            this.TxtSubGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtSubGroupCode.Location = new System.Drawing.Point(95, 65);
            this.TxtSubGroupCode.Name = "TxtSubGroupCode";
            this.TxtSubGroupCode.Size = new System.Drawing.Size(121, 21);
            this.TxtSubGroupCode.TabIndex = 19;
            this.TxtSubGroupCode.DoubleClick += new System.EventHandler(this.TxtSubGroupCode_DoubleClick);
            this.TxtSubGroupCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGroupCode_KeyDown);
            this.TxtSubGroupCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubGroupCode_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnPrint.Location = new System.Drawing.Point(986, 53);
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
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnExport.Location = new System.Drawing.Point(893, 50);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 17;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.BtnRefresh.Location = new System.Drawing.Point(986, 17);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 16;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // TxtMainGroupCode
            // 
            this.TxtMainGroupCode.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.TxtMainGroupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtMainGroupCode.Location = new System.Drawing.Point(893, 17);
            this.TxtMainGroupCode.Name = "TxtMainGroupCode";
            this.TxtMainGroupCode.Size = new System.Drawing.Size(75, 23);
            this.TxtMainGroupCode.TabIndex = 15;
            this.TxtMainGroupCode.Text = "&Process";
            this.TxtMainGroupCode.UseVisualStyleBackColor = true;
            this.TxtMainGroupCode.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(767, 17);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(16, 20);
            this.DTP2.TabIndex = 14;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.DTP1.Location = new System.Drawing.Point(609, 17);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(16, 21);
            this.DTP1.TabIndex = 13;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label5.Location = new System.Drawing.Point(627, 21);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(56, 15);
            this.label5.TabIndex = 12;
            this.label5.Text = "To Date :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label4.Location = new System.Drawing.Point(450, 21);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(71, 15);
            this.label4.TabIndex = 11;
            this.label4.Text = "From Date :";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtToDate.Location = new System.Drawing.Point(683, 17);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(100, 21);
            this.TxtToDate.TabIndex = 10;
            this.TxtToDate.TextChanged += new System.EventHandler(this.TxtToDate_TextChanged);
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtFromDate.Location = new System.Drawing.Point(525, 17);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(100, 21);
            this.TxtFromDate.TabIndex = 9;
            this.TxtFromDate.TextChanged += new System.EventHandler(this.TxtFromDate_TextChanged);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Validated += new System.EventHandler(this.TxtFromDate_Validated);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtItemName.Location = new System.Drawing.Point(659, 45);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(195, 21);
            this.TxtItemName.TabIndex = 8;
            // 
            // TxtMainGpName
            // 
            this.TxtMainGpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtMainGpName.Location = new System.Drawing.Point(213, 41);
            this.TxtMainGpName.Name = "TxtMainGpName";
            this.TxtMainGpName.Size = new System.Drawing.Size(223, 21);
            this.TxtMainGpName.TabIndex = 7;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtLocName.Location = new System.Drawing.Point(213, 15);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(223, 21);
            this.TxtLocName.TabIndex = 6;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label3.Location = new System.Drawing.Point(452, 48);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(69, 15);
            this.label3.TabIndex = 5;
            this.label3.Text = "Item Code :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.Location = new System.Drawing.Point(14, 44);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(78, 15);
            this.label2.TabIndex = 4;
            this.label2.Text = "Main Group :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label1.Location = new System.Drawing.Point(32, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(60, 15);
            this.label1.TabIndex = 3;
            this.label1.Text = "Location :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtItemCode.Location = new System.Drawing.Point(525, 45);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(135, 21);
            this.TxtItemCode.TabIndex = 2;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // TxtMainGroupCodeS
            // 
            this.TxtMainGroupCodeS.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupCodeS.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtMainGroupCodeS.Location = new System.Drawing.Point(95, 41);
            this.TxtMainGroupCodeS.Name = "TxtMainGroupCodeS";
            this.TxtMainGroupCodeS.Size = new System.Drawing.Size(121, 21);
            this.TxtMainGroupCodeS.TabIndex = 1;
            this.TxtMainGroupCodeS.DoubleClick += new System.EventHandler(this.TxtIndNo_DoubleClick);
            this.TxtMainGroupCodeS.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIndNo_KeyDown);
            this.TxtMainGroupCodeS.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIndNo_KeyPress);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.TxtLocationCode.Location = new System.Drawing.Point(95, 15);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(119, 21);
            this.TxtLocationCode.TabIndex = 0;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GridIndent);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 93);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1076, 401);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridIndent
            // 
            this.GridIndent.AllowEditing = false;
            this.GridIndent.BackColor = System.Drawing.Color.White;
            this.GridIndent.ColumnInfo = resources.GetString("GridIndent.ColumnInfo");
            this.GridIndent.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridIndent.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GridIndent.ForeColor = System.Drawing.Color.Black;
            this.GridIndent.Location = new System.Drawing.Point(3, 16);
            this.GridIndent.Name = "GridIndent";
            this.GridIndent.Rows.DefaultSize = 19;
            this.GridIndent.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Column;
            this.GridIndent.Size = new System.Drawing.Size(1070, 382);
            this.GridIndent.StyleInfo = resources.GetString("GridIndent.StyleInfo");
            this.GridIndent.TabIndex = 463;
            // 
            // FrmInventoryRpt
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1076, 494);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmInventoryRpt";
            this.Tag = "Inventory Report";
            this.Text = "Inventory ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.IndentVsPORpt_FormClosing);
            this.Load += new System.EventHandler(this.IndentVsPORpt_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridIndent)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.C1FlexGrid GridIndent;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtMainGroupCodeS;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtMainGpName;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button TxtMainGroupCode;
        private System.Windows.Forms.TextBox TxtSubGroupName;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtSubGroupCode;
    }
}