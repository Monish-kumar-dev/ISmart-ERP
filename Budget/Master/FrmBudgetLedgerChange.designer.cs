namespace SWOT_MFG
{
    partial class FrmBudgetLedgerChange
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBudgetLedgerChange));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.lblOption = new System.Windows.Forms.Label();
            this.TxtLedgerName = new System.Windows.Forms.TextBox();
            this.btnExport = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.txtCustomerGroup = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.TxtDeptCode = new System.Windows.Forms.TextBox();
            this.TxtDeptName = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtLedgerCode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtLedgerAmt = new System.Windows.Forms.TextBox();
            this.TxtLedpendAmt = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtTransferlCode = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtTranLName = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.Pnlledger = new System.Windows.Forms.Panel();
            this.PnlPurIndent = new System.Windows.Forms.Panel();
            this.FlexGridPurIndNote = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Pnlledger.SuspendLayout();
            this.PnlPurIndent.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGridPurIndNote)).BeginInit();
            this.SuspendLayout();
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.WhiteSmoke;
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(922, 390);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(80, 27);
            this.button2.TabIndex = 213;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.WhiteSmoke;
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1045, 346);
            this.button1.Margin = new System.Windows.Forms.Padding(4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(80, 27);
            this.button1.TabIndex = 200;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(839, 455);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(163, 27);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(516, 42);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.Size = new System.Drawing.Size(194, 26);
            this.TxtEntryDate.TabIndex = 229;
            this.TxtEntryDate.DoubleClick += new System.EventHandler(this.txtProductNo_DoubleClick);
            this.TxtEntryDate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtProductNo_KeyDown);
            this.TxtEntryDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtProductNo_KeyPress);
            // 
            // lblOption
            // 
            this.lblOption.AutoSize = true;
            this.lblOption.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblOption.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.lblOption.Location = new System.Drawing.Point(433, 45);
            this.lblOption.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblOption.Name = "lblOption";
            this.lblOption.Size = new System.Drawing.Size(79, 18);
            this.lblOption.TabIndex = 230;
            this.lblOption.Text = "Entry Date :";
            // 
            // TxtLedgerName
            // 
            this.TxtLedgerName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLedgerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLedgerName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLedgerName.Location = new System.Drawing.Point(539, 31);
            this.TxtLedgerName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLedgerName.Name = "TxtLedgerName";
            this.TxtLedgerName.Size = new System.Drawing.Size(194, 26);
            this.TxtLedgerName.TabIndex = 231;
            // 
            // btnExport
            // 
            this.btnExport.BackColor = System.Drawing.Color.WhiteSmoke;
            this.btnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnExport.ForeColor = System.Drawing.Color.Black;
            this.btnExport.Location = new System.Drawing.Point(328, 361);
            this.btnExport.Margin = new System.Windows.Forms.Padding(4);
            this.btnExport.Name = "btnExport";
            this.btnExport.Size = new System.Drawing.Size(131, 27);
            this.btnExport.TabIndex = 432;
            this.btnExport.Text = "Ledger Transfer";
            this.btnExport.UseVisualStyleBackColor = false;
            this.btnExport.Click += new System.EventHandler(this.btnExport_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label1.Location = new System.Drawing.Point(77, 33);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(92, 18);
            this.label1.TabIndex = 433;
            this.label1.Text = "Ledger Code :";
            // 
            // txtCustomerGroup
            // 
            this.txtCustomerGroup.BackColor = System.Drawing.SystemColors.Window;
            this.txtCustomerGroup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCustomerGroup.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCustomerGroup.Location = new System.Drawing.Point(739, 385);
            this.txtCustomerGroup.Margin = new System.Windows.Forms.Padding(4);
            this.txtCustomerGroup.Name = "txtCustomerGroup";
            this.txtCustomerGroup.Size = new System.Drawing.Size(23, 26);
            this.txtCustomerGroup.TabIndex = 434;
            this.txtCustomerGroup.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label2.Location = new System.Drawing.Point(121, 11);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(44, 18);
            this.label2.TabIndex = 435;
            this.label2.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Purchase Indent",
            "Subcontractor Po",
            "Service Po",
            "Cash Expense"});
            this.CmbType.Location = new System.Drawing.Point(162, 11);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(200, 23);
            this.CmbType.TabIndex = 436;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label3.Location = new System.Drawing.Point(100, 42);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(65, 18);
            this.label3.TabIndex = 437;
            this.label3.Text = "EntryNo :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(162, 39);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.Size = new System.Drawing.Size(200, 26);
            this.TxtEntryNo.TabIndex = 438;
            this.TxtEntryNo.DoubleClick += new System.EventHandler(this.TxtEntryNo_DoubleClick);
            this.TxtEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEntryNo_KeyDown);
            this.TxtEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEntryNo_KeyPress);
            // 
            // TxtDeptCode
            // 
            this.TxtDeptCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptCode.Location = new System.Drawing.Point(162, 70);
            this.TxtDeptCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtDeptCode.Name = "TxtDeptCode";
            this.TxtDeptCode.Size = new System.Drawing.Size(200, 26);
            this.TxtDeptCode.TabIndex = 439;
            // 
            // TxtDeptName
            // 
            this.TxtDeptName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeptName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeptName.Location = new System.Drawing.Point(516, 72);
            this.TxtDeptName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtDeptName.Name = "TxtDeptName";
            this.TxtDeptName.Size = new System.Drawing.Size(194, 26);
            this.TxtDeptName.TabIndex = 440;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label4.Location = new System.Drawing.Point(441, 34);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(97, 18);
            this.label4.TabIndex = 441;
            this.label4.Text = "Ledger Name :";
            // 
            // TxtLedgerCode
            // 
            this.TxtLedgerCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLedgerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLedgerCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLedgerCode.Location = new System.Drawing.Point(171, 30);
            this.TxtLedgerCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLedgerCode.Name = "TxtLedgerCode";
            this.TxtLedgerCode.Size = new System.Drawing.Size(200, 26);
            this.TxtLedgerCode.TabIndex = 442;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label5.Location = new System.Drawing.Point(426, 75);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(85, 18);
            this.label5.TabIndex = 443;
            this.label5.Text = "Dept Name :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label6.Location = new System.Drawing.Point(81, 73);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(80, 18);
            this.label6.TabIndex = 444;
            this.label6.Text = "Dept Code :";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label7.Location = new System.Drawing.Point(58, 67);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(110, 18);
            this.label7.TabIndex = 445;
            this.label7.Text = "Ledger Amount :";
            // 
            // TxtLedgerAmt
            // 
            this.TxtLedgerAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLedgerAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLedgerAmt.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLedgerAmt.Location = new System.Drawing.Point(171, 62);
            this.TxtLedgerAmt.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLedgerAmt.Name = "TxtLedgerAmt";
            this.TxtLedgerAmt.Size = new System.Drawing.Size(200, 26);
            this.TxtLedgerAmt.TabIndex = 446;
            // 
            // TxtLedpendAmt
            // 
            this.TxtLedpendAmt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLedpendAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLedpendAmt.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLedpendAmt.Location = new System.Drawing.Point(171, 125);
            this.TxtLedpendAmt.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLedpendAmt.Name = "TxtLedpendAmt";
            this.TxtLedpendAmt.Size = new System.Drawing.Size(200, 26);
            this.TxtLedpendAmt.TabIndex = 452;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label8.Location = new System.Drawing.Point(5, 126);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(164, 18);
            this.label8.TabIndex = 451;
            this.label8.Text = "Ledger Pending Amount :";
            // 
            // TxtTransferlCode
            // 
            this.TxtTransferlCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTransferlCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransferlCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransferlCode.Location = new System.Drawing.Point(171, 93);
            this.TxtTransferlCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtTransferlCode.Name = "TxtTransferlCode";
            this.TxtTransferlCode.Size = new System.Drawing.Size(200, 26);
            this.TxtTransferlCode.TabIndex = 450;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label10.Location = new System.Drawing.Point(24, 96);
            this.label10.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(145, 18);
            this.label10.TabIndex = 448;
            this.label10.Text = "Transfer Ledger Code :";
            // 
            // TxtTranLName
            // 
            this.TxtTranLName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTranLName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTranLName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTranLName.Location = new System.Drawing.Point(541, 103);
            this.TxtTranLName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtTranLName.Name = "TxtTranLName";
            this.TxtTranLName.Size = new System.Drawing.Size(192, 26);
            this.TxtTranLName.TabIndex = 447;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label11.Location = new System.Drawing.Point(388, 106);
            this.label11.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(150, 18);
            this.label11.TabIndex = 453;
            this.label11.Text = "Transfer Ledger Name :";
            // 
            // Pnlledger
            // 
            this.Pnlledger.Controls.Add(this.label1);
            this.Pnlledger.Controls.Add(this.label11);
            this.Pnlledger.Controls.Add(this.TxtLedgerName);
            this.Pnlledger.Controls.Add(this.TxtLedpendAmt);
            this.Pnlledger.Controls.Add(this.label4);
            this.Pnlledger.Controls.Add(this.label8);
            this.Pnlledger.Controls.Add(this.TxtLedgerCode);
            this.Pnlledger.Controls.Add(this.TxtTransferlCode);
            this.Pnlledger.Controls.Add(this.label7);
            this.Pnlledger.Controls.Add(this.label10);
            this.Pnlledger.Controls.Add(this.TxtLedgerAmt);
            this.Pnlledger.Controls.Add(this.TxtTranLName);
            this.Pnlledger.Location = new System.Drawing.Point(4, 103);
            this.Pnlledger.Name = "Pnlledger";
            this.Pnlledger.Size = new System.Drawing.Size(757, 236);
            this.Pnlledger.TabIndex = 454;
            // 
            // PnlPurIndent
            // 
            this.PnlPurIndent.Controls.Add(this.FlexGridPurIndNote);
            this.PnlPurIndent.Location = new System.Drawing.Point(4, 103);
            this.PnlPurIndent.Name = "PnlPurIndent";
            this.PnlPurIndent.Size = new System.Drawing.Size(757, 236);
            this.PnlPurIndent.TabIndex = 454;
            // 
            // FlexGridPurIndNote
            // 
            this.FlexGridPurIndNote.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexGridPurIndNote.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGridPurIndNote.ColumnInfo = resources.GetString("FlexGridPurIndNote.ColumnInfo");
            this.FlexGridPurIndNote.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGridPurIndNote.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexGridPurIndNote.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGridPurIndNote.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGridPurIndNote.Location = new System.Drawing.Point(5, 6);
            this.FlexGridPurIndNote.Name = "FlexGridPurIndNote";
            this.FlexGridPurIndNote.Rows.Count = 2;
            this.FlexGridPurIndNote.Rows.DefaultSize = 20;
            this.FlexGridPurIndNote.Rows.MaxSize = 40;
            this.FlexGridPurIndNote.Rows.MinSize = 20;
            this.FlexGridPurIndNote.ShowCursor = true;
            this.FlexGridPurIndNote.Size = new System.Drawing.Size(745, 223);
            this.FlexGridPurIndNote.StyleInfo = resources.GetString("FlexGridPurIndNote.StyleInfo");
            this.FlexGridPurIndNote.TabIndex = 3;
            this.FlexGridPurIndNote.Tag = "SSONOOOSNOSSSOOOO";
            this.FlexGridPurIndNote.DoubleClick += new System.EventHandler(this.FlexGridPurIndNote_DoubleClick);
            this.FlexGridPurIndNote.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexGridPurIndNote_KeyDown);
            this.FlexGridPurIndNote.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlexGridPurIndNote_KeyPress);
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
            // FrmBudgetLedgerChange
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(764, 413);
            this.Controls.Add(this.PnlPurIndent);
            this.Controls.Add(this.Pnlledger);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtDeptName);
            this.Controls.Add(this.TxtDeptCode);
            this.Controls.Add(this.TxtEntryNo);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.btnExport);
            this.Controls.Add(this.TxtEntryDate);
            this.Controls.Add(this.lblOption);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.txtCustomerGroup);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBudgetLedgerChange";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Ledger Transfer";
            this.Pnlledger.ResumeLayout(false);
            this.Pnlledger.PerformLayout();
            this.PnlPurIndent.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGridPurIndNote)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button btnExport;
        internal System.Windows.Forms.Label label1;
        internal System.Windows.Forms.TextBox txtCustomerGroup;
        internal System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbType;
        internal System.Windows.Forms.Label label3;
        internal System.Windows.Forms.TextBox TxtDeptName;
        internal System.Windows.Forms.Label label4;
        internal System.Windows.Forms.Label label5;
        internal System.Windows.Forms.Label label6;
        internal System.Windows.Forms.Label label7;
        internal System.Windows.Forms.Label label8;
        internal System.Windows.Forms.Label label10;
        internal System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtEntryNo;
        private System.Windows.Forms.Label lblOption;
        private System.Windows.Forms.TextBox TxtLedgerAmt;
        private System.Windows.Forms.TextBox TxtLedgerName;
        private System.Windows.Forms.TextBox TxtTransferlCode;
        private System.Windows.Forms.TextBox TxtDeptCode;
        private System.Windows.Forms.TextBox TxtLedgerCode;
        private System.Windows.Forms.TextBox TxtLedpendAmt;
        private System.Windows.Forms.TextBox TxtTranLName;
        private System.Windows.Forms.TextBox TxtEntryDate;
        private System.Windows.Forms.Panel Pnlledger;
        private System.Windows.Forms.Panel PnlPurIndent;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGridPurIndNote;
    }
}