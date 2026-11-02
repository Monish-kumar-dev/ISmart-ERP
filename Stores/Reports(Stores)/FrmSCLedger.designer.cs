namespace SWOT_MFG
{
    partial class FrmSCLedger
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSCLedger));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblItem = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.TxtSupCode = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.GrdStockLedger = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblNoRecordFound = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.txtScName = new System.Windows.Forms.TextBox();
            this.BTnExport = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.txtScCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.BtnProcess2 = new System.Windows.Forms.Button();
            this.BtnRefress = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockLedger)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(628, 41);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(74, 15);
            this.LblItem.TabIndex = 28;
            this.LblItem.Text = "Item Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(703, 40);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(177, 21);
            this.TxtItemName.TabIndex = 4;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.TextChanged += new System.EventHandler(this.TxtItemName_TextChanged);
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown_1);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress_1);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(886, 42);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(287, 13);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 199;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(222, 124);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(159, 21);
            this.TxtItemCode.TabIndex = 202;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            this.TxtItemCode.TextChanged += new System.EventHandler(this.TxtItemCode_TextChanged);
            // 
            // TxtSub
            // 
            this.TxtSub.BackColor = System.Drawing.Color.White;
            this.TxtSub.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSub.Location = new System.Drawing.Point(106, 124);
            this.TxtSub.Name = "TxtSub";
            this.TxtSub.ReadOnly = true;
            this.TxtSub.Size = new System.Drawing.Size(204, 21);
            this.TxtSub.TabIndex = 219;
            this.TxtSub.Tag = "";
            this.TxtSub.Visible = false;
            this.TxtSub.TextChanged += new System.EventHandler(this.TxtSub_TextChanged);
            this.TxtSub.DoubleClick += new System.EventHandler(this.TxtSub_DoubleClick);
            this.TxtSub.Enter += new System.EventHandler(this.TxtSub_Enter);
            this.TxtSub.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSub_KeyDown);
            this.TxtSub.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSub_KeyPress);
            this.TxtSub.Leave += new System.EventHandler(this.TxtSub_Leave);
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.Location = new System.Drawing.Point(32, 125);
            this.LblSub.Name = "LblSub";
            this.LblSub.Size = new System.Drawing.Size(72, 15);
            this.LblSub.TabIndex = 220;
            this.LblSub.Text = "Sub Group :";
            this.LblSub.Visible = false;
            // 
            // TxtSupCode
            // 
            this.TxtSupCode.BackColor = System.Drawing.Color.White;
            this.TxtSupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSupCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSupCode.Location = new System.Drawing.Point(119, 69);
            this.TxtSupCode.Name = "TxtSupCode";
            this.TxtSupCode.ReadOnly = true;
            this.TxtSupCode.Size = new System.Drawing.Size(72, 21);
            this.TxtSupCode.TabIndex = 221;
            this.TxtSupCode.Tag = "";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.DTP5.Location = new System.Drawing.Point(517, 13);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 20);
            this.DTP5.TabIndex = 1;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(445, 13);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 1;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(399, 15);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 429;
            this.LblFrom.Text = "From :";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(772, 11);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 2;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            this.DTP6.Validated += new System.EventHandler(this.DTP6_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(703, 11);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 2;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(674, 13);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 433;
            this.LblTo.Text = "To :";
            // 
            // GrdStockLedger
            // 
            this.GrdStockLedger.ColumnInfo = resources.GetString("GrdStockLedger.ColumnInfo");
            this.GrdStockLedger.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdStockLedger.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdStockLedger.ForeColor = System.Drawing.SystemColors.ControlText;
            this.GrdStockLedger.Location = new System.Drawing.Point(3, 17);
            this.GrdStockLedger.Name = "GrdStockLedger";
            this.GrdStockLedger.Rows.Count = 1;
            this.GrdStockLedger.Rows.DefaultSize = 20;
            this.GrdStockLedger.Size = new System.Drawing.Size(1285, 434);
            this.GrdStockLedger.StyleInfo = resources.GetString("GrdStockLedger.StyleInfo");
            this.GrdStockLedger.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdStockLedger.TabIndex = 436;
            // 
            // LblNoRecordFound
            // 
            this.LblNoRecordFound.AutoSize = true;
            this.LblNoRecordFound.Font = new System.Drawing.Font("Arial", 14.25F, System.Drawing.FontStyle.Bold);
            this.LblNoRecordFound.ForeColor = System.Drawing.Color.Navy;
            this.LblNoRecordFound.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblNoRecordFound.Location = new System.Drawing.Point(375, 230);
            this.LblNoRecordFound.Name = "LblNoRecordFound";
            this.LblNoRecordFound.Size = new System.Drawing.Size(472, 22);
            this.LblNoRecordFound.TabIndex = 437;
            this.LblNoRecordFound.Text = "----- MUST SELECT SUBCONTRACTOR && ITEM -----";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblNoRecordFound);
            this.groupBox1.Controls.Add(this.GrdStockLedger);
            this.groupBox1.Controls.Add(this.TxtSupCode);
            this.groupBox1.Controls.Add(this.TxtSub);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.LblSub);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox1.Location = new System.Drawing.Point(0, 68);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1291, 454);
            this.groupBox1.TabIndex = 438;
            this.groupBox1.TabStop = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.button1);
            this.groupBox2.Controls.Add(this.BtnProcess);
            this.groupBox2.Controls.Add(this.txtScName);
            this.groupBox2.Controls.Add(this.BTnExport);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.txtScCode);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.CmbRptType);
            this.groupBox2.Controls.Add(this.LblFrom);
            this.groupBox2.Controls.Add(this.LblTo);
            this.groupBox2.Controls.Add(this.DTP6);
            this.groupBox2.Controls.Add(this.label24);
            this.groupBox2.Controls.Add(this.TxtTo);
            this.groupBox2.Controls.Add(this.DTP5);
            this.groupBox2.Controls.Add(this.Lblhp1);
            this.groupBox2.Controls.Add(this.LblItem);
            this.groupBox2.Controls.Add(this.TxtFrom);
            this.groupBox2.Controls.Add(this.TxtItemName);
            this.groupBox2.Controls.Add(this.TxtLocationName);
            this.groupBox2.Controls.Add(this.TxtLocationCode);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1291, 70);
            this.groupBox2.TabIndex = 441;
            this.groupBox2.TabStop = false;
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Image = ((System.Drawing.Image)(resources.GetObject("button1.Image")));
            this.button1.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.button1.Location = new System.Drawing.Point(1088, 39);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(94, 25);
            this.button1.TabIndex = 449;
            this.button1.Text = "Pdf";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click_1);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Image = ((System.Drawing.Image)(resources.GetObject("BtnProcess.Image")));
            this.BtnProcess.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnProcess.Location = new System.Drawing.Point(992, 11);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(94, 27);
            this.BtnProcess.TabIndex = 448;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // txtScName
            // 
            this.txtScName.BackColor = System.Drawing.Color.White;
            this.txtScName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtScName.Location = new System.Drawing.Point(445, 40);
            this.txtScName.Name = "txtScName";
            this.txtScName.ReadOnly = true;
            this.txtScName.Size = new System.Drawing.Size(175, 21);
            this.txtScName.TabIndex = 3;
            this.txtScName.Tag = "";
            this.txtScName.DoubleClick += new System.EventHandler(this.txtScName_DoubleClick);
            this.txtScName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtScName_KeyDown);
            this.txtScName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtScName_KeyPress);
            // 
            // BTnExport
            // 
            this.BTnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BTnExport.Image = ((System.Drawing.Image)(resources.GetObject("BTnExport.Image")));
            this.BTnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BTnExport.Location = new System.Drawing.Point(992, 39);
            this.BTnExport.Name = "BTnExport";
            this.BTnExport.Size = new System.Drawing.Size(94, 25);
            this.BTnExport.TabIndex = 440;
            this.BTnExport.Text = "Export";
            this.BTnExport.UseVisualStyleBackColor = true;
            this.BTnExport.Click += new System.EventHandler(this.button2_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(318, 41);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(126, 15);
            this.label3.TabIndex = 447;
            this.label3.Text = "Subcontractor Name :";
            // 
            // txtScCode
            // 
            this.txtScCode.BackColor = System.Drawing.Color.White;
            this.txtScCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtScCode.Location = new System.Drawing.Point(445, 40);
            this.txtScCode.Name = "txtScCode";
            this.txtScCode.ReadOnly = true;
            this.txtScCode.Size = new System.Drawing.Size(91, 21);
            this.txtScCode.TabIndex = 0;
            this.txtScCode.TabStop = false;
            this.txtScCode.Tag = "";
            this.txtScCode.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(40, 14);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 445;
            this.label1.Text = "Type :";
            // 
            // CmbRptType
            // 
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "Ledger Details",
            "Cummulative",
            "All"});
            this.CmbRptType.Location = new System.Drawing.Point(83, 13);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(184, 23);
            this.CmbRptType.TabIndex = 0;
            this.CmbRptType.TabStop = false;
            this.CmbRptType.SelectedIndexChanged += new System.EventHandler(this.CmbRptType_SelectedIndexChanged);
            this.CmbRptType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbRptType_KeyDown);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(19, 42);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(60, 15);
            this.label24.TabIndex = 442;
            this.label24.Text = "Location :";
            this.label24.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(83, 40);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 0;
            this.TxtLocationName.Tag = "";
            this.TxtLocationName.Visible = false;
            this.TxtLocationName.TextChanged += new System.EventHandler(this.TxtLocationName_TextChanged);
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.Enter += new System.EventHandler(this.TxtLocationName_Enter);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            this.TxtLocationName.Leave += new System.EventHandler(this.TxtLocationName_Leave);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(83, 40);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 441;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.Visible = false;
            // 
            // BtnProcess2
            // 
            this.BtnProcess2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess2.BackgroundImage")));
            this.BtnProcess2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess2.ForeColor = System.Drawing.Color.White;
            this.BtnProcess2.Location = new System.Drawing.Point(578, 124);
            this.BtnProcess2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess2.Name = "BtnProcess2";
            this.BtnProcess2.Size = new System.Drawing.Size(100, 32);
            this.BtnProcess2.TabIndex = 13;
            this.BtnProcess2.Text = "&Process";
            this.BtnProcess2.UseVisualStyleBackColor = true;
            this.BtnProcess2.Visible = false;
            this.BtnProcess2.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRefress
            // 
            this.BtnRefress.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefress.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefress.Image")));
            this.BtnRefress.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefress.Location = new System.Drawing.Point(1088, 11);
            this.BtnRefress.Name = "BtnRefress";
            this.BtnRefress.Size = new System.Drawing.Size(94, 27);
            this.BtnRefress.TabIndex = 439;
            this.BtnRefress.Text = "&Refresh";
            this.BtnRefress.UseVisualStyleBackColor = true;
            this.BtnRefress.Click += new System.EventHandler(this.button1_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "JobCard No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 130;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "JobCard Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 270;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "GRN No";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.Width = 200;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Supplier Code";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.Width = 150;
            // 
            // dataGridViewTextBoxColumn5
            // 
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.dataGridViewTextBoxColumn5.DefaultCellStyle = dataGridViewCellStyle1;
            this.dataGridViewTextBoxColumn5.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn5.Width = 200;
            // 
            // dataGridViewTextBoxColumn6
            // 
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F0";
            this.dataGridViewTextBoxColumn6.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTextBoxColumn6.HeaderText = "Item Code";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.ReadOnly = true;
            this.dataGridViewTextBoxColumn6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn6.Width = 150;
            // 
            // dataGridViewTextBoxColumn7
            // 
            this.dataGridViewTextBoxColumn7.HeaderText = "Item Name";
            this.dataGridViewTextBoxColumn7.Name = "dataGridViewTextBoxColumn7";
            this.dataGridViewTextBoxColumn7.ReadOnly = true;
            this.dataGridViewTextBoxColumn7.Width = 200;
            // 
            // dataGridViewTextBoxColumn8
            // 
            this.dataGridViewTextBoxColumn8.HeaderText = "Reson";
            this.dataGridViewTextBoxColumn8.Name = "dataGridViewTextBoxColumn8";
            this.dataGridViewTextBoxColumn8.Width = 200;
            // 
            // FrmSCLedger
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1291, 522);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.BtnProcess2);
            this.Controls.Add(this.BtnRefress);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.LblHp3);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSCLedger";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "SubContractor Ledger";
            this.Activated += new System.EventHandler(this.FrmJobInitiationNote_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJobInitiationNote_FormClosing);
            this.Load += new System.EventHandler(this.FrmJobInitiationNote_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockLedger)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Button BtnProcess2;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSupCode;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdStockLedger;
        private System.Windows.Forms.Label LblNoRecordFound;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BTnExport;
        private System.Windows.Forms.Button BtnRefress;
        private System.Windows.Forms.GroupBox groupBox2;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label label24;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbRptType;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtScCode;
        private System.Windows.Forms.TextBox txtScName;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button button1;
    }
}