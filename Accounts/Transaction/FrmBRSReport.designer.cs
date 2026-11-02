namespace SWOT_MFG
{
    partial class FrmBRSReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBRSReport));
            this.c1NumericEdit1 = new C1.Win.C1Input.C1NumericEdit();
            this.FlxGrdRecon = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.txtBalanceAsperBank = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.txtReceiptPnd = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.txtPaymentPend = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.txtLedgerBalance = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtDifferenceAmt = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtTotalPayments = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtTotalReceipts = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.LblToDate = new System.Windows.Forms.Label();
            this.TxtBalance = new System.Windows.Forms.TextBox();
            this.TxtAccountName = new System.Windows.Forms.TextBox();
            this.TxtAccountCode = new System.Windows.Forms.TextBox();
            this.LblBalanceAmount = new System.Windows.Forms.Label();
            this.LblPaidBy = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.txtPreviousDayBalance = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnPdfExport = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.ChkReconciled = new System.Windows.Forms.CheckBox();
            this.LblReceivedHelp = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.TxtCashinHand = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.c1NumericEdit1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRecon)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // c1NumericEdit1
            // 
            this.c1NumericEdit1.AutoOpen = false;
            this.c1NumericEdit1.ImagePadding = new System.Windows.Forms.Padding(0);
            this.c1NumericEdit1.Location = new System.Drawing.Point(679, 323);
            this.c1NumericEdit1.Name = "c1NumericEdit1";
            this.c1NumericEdit1.ReadOnly = true;
            this.c1NumericEdit1.Size = new System.Drawing.Size(121, 19);
            this.c1NumericEdit1.TabIndex = 285;
            this.c1NumericEdit1.Tag = null;
            this.c1NumericEdit1.Visible = false;
            // 
            // FlxGrdRecon
            // 
            this.FlxGrdRecon.AllowAddNew = true;
            this.FlxGrdRecon.AllowDelete = true;
            this.FlxGrdRecon.BackColor = System.Drawing.Color.White;
            this.FlxGrdRecon.ColumnInfo = resources.GetString("FlxGrdRecon.ColumnInfo");
            this.FlxGrdRecon.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdRecon.Location = new System.Drawing.Point(6, 16);
            this.FlxGrdRecon.Name = "FlxGrdRecon";
            this.FlxGrdRecon.Rows.Count = 1;
            this.FlxGrdRecon.Rows.DefaultSize = 20;
            this.FlxGrdRecon.Size = new System.Drawing.Size(1243, 366);
            this.FlxGrdRecon.StyleInfo = resources.GetString("FlxGrdRecon.StyleInfo");
            this.FlxGrdRecon.TabIndex = 284;
            this.FlxGrdRecon.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdRecon_SetupEditor);
            // 
            // txtBalanceAsperBank
            // 
            this.txtBalanceAsperBank.BackColor = System.Drawing.Color.White;
            this.txtBalanceAsperBank.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtBalanceAsperBank.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtBalanceAsperBank.Location = new System.Drawing.Point(1092, 486);
            this.txtBalanceAsperBank.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtBalanceAsperBank.Name = "txtBalanceAsperBank";
            this.txtBalanceAsperBank.ReadOnly = true;
            this.txtBalanceAsperBank.Size = new System.Drawing.Size(105, 21);
            this.txtBalanceAsperBank.TabIndex = 10;
            this.txtBalanceAsperBank.TabStop = false;
            this.txtBalanceAsperBank.Tag = "";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.Location = new System.Drawing.Point(961, 486);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(127, 15);
            this.label10.TabIndex = 282;
            this.label10.Text = "Balance As Per Bank :";
            // 
            // txtReceiptPnd
            // 
            this.txtReceiptPnd.BackColor = System.Drawing.Color.White;
            this.txtReceiptPnd.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtReceiptPnd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtReceiptPnd.Location = new System.Drawing.Point(1092, 461);
            this.txtReceiptPnd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtReceiptPnd.Name = "txtReceiptPnd";
            this.txtReceiptPnd.ReadOnly = true;
            this.txtReceiptPnd.Size = new System.Drawing.Size(105, 21);
            this.txtReceiptPnd.TabIndex = 9;
            this.txtReceiptPnd.TabStop = false;
            this.txtReceiptPnd.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(840, 464);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(248, 15);
            this.label9.TabIndex = 280;
            this.label9.Text = "Cheque Deposited But Not Cleared in Bank :";
            // 
            // txtPaymentPend
            // 
            this.txtPaymentPend.BackColor = System.Drawing.Color.White;
            this.txtPaymentPend.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPaymentPend.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPaymentPend.Location = new System.Drawing.Point(1092, 411);
            this.txtPaymentPend.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtPaymentPend.Name = "txtPaymentPend";
            this.txtPaymentPend.ReadOnly = true;
            this.txtPaymentPend.Size = new System.Drawing.Size(105, 21);
            this.txtPaymentPend.TabIndex = 8;
            this.txtPaymentPend.TabStop = false;
            this.txtPaymentPend.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(860, 413);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(228, 15);
            this.label5.TabIndex = 278;
            this.label5.Text = "Cheque Issued But Not Cleared in Bank :";
            // 
            // txtLedgerBalance
            // 
            this.txtLedgerBalance.BackColor = System.Drawing.Color.White;
            this.txtLedgerBalance.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtLedgerBalance.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtLedgerBalance.Location = new System.Drawing.Point(1092, 386);
            this.txtLedgerBalance.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtLedgerBalance.Name = "txtLedgerBalance";
            this.txtLedgerBalance.ReadOnly = true;
            this.txtLedgerBalance.Size = new System.Drawing.Size(105, 21);
            this.txtLedgerBalance.TabIndex = 7;
            this.txtLedgerBalance.TabStop = false;
            this.txtLedgerBalance.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(950, 388);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(138, 15);
            this.label4.TabIndex = 276;
            this.label4.Text = "Balance As Per Ledger :";
            // 
            // TxtDifferenceAmt
            // 
            this.TxtDifferenceAmt.BackColor = System.Drawing.Color.White;
            this.TxtDifferenceAmt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDifferenceAmt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDifferenceAmt.Location = new System.Drawing.Point(1092, 511);
            this.TxtDifferenceAmt.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDifferenceAmt.Name = "TxtDifferenceAmt";
            this.TxtDifferenceAmt.ReadOnly = true;
            this.TxtDifferenceAmt.Size = new System.Drawing.Size(105, 21);
            this.TxtDifferenceAmt.TabIndex = 11;
            this.TxtDifferenceAmt.TabStop = false;
            this.TxtDifferenceAmt.Tag = "";
            this.TxtDifferenceAmt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDifferenceAmt_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(1019, 512);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(69, 15);
            this.label8.TabIndex = 92;
            this.label8.Text = "Difference :";
            // 
            // TxtTotalPayments
            // 
            this.TxtTotalPayments.BackColor = System.Drawing.Color.White;
            this.TxtTotalPayments.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalPayments.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalPayments.Location = new System.Drawing.Point(1092, 359);
            this.TxtTotalPayments.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTotalPayments.Name = "TxtTotalPayments";
            this.TxtTotalPayments.ReadOnly = true;
            this.TxtTotalPayments.Size = new System.Drawing.Size(105, 21);
            this.TxtTotalPayments.TabIndex = 6;
            this.TxtTotalPayments.TabStop = false;
            this.TxtTotalPayments.Tag = "";
            this.TxtTotalPayments.Visible = false;
            this.TxtTotalPayments.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTotalPayments_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(942, 361);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(146, 15);
            this.label7.TabIndex = 90;
            this.label7.Text = "Total Pending Payments :";
            this.label7.Visible = false;
            // 
            // TxtTotalReceipts
            // 
            this.TxtTotalReceipts.BackColor = System.Drawing.Color.White;
            this.TxtTotalReceipts.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalReceipts.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalReceipts.Location = new System.Drawing.Point(842, 359);
            this.TxtTotalReceipts.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTotalReceipts.Name = "TxtTotalReceipts";
            this.TxtTotalReceipts.ReadOnly = true;
            this.TxtTotalReceipts.Size = new System.Drawing.Size(87, 21);
            this.TxtTotalReceipts.TabIndex = 5;
            this.TxtTotalReceipts.TabStop = false;
            this.TxtTotalReceipts.Tag = "";
            this.TxtTotalReceipts.Visible = false;
            this.TxtTotalReceipts.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTotalReceipts_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(701, 361);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(140, 15);
            this.label6.TabIndex = 88;
            this.label6.Text = "Total Pending Receipts :";
            this.label6.Visible = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(973, 14);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 28);
            this.BtnProcess.TabIndex = 2;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(636, 21);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 7;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(615, 19);
            this.DTP2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 21);
            this.DTP2.TabIndex = 24;
            this.DTP2.TabStop = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(854, 19);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 15;
            this.DTP1.TabStop = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(474, 21);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(71, 15);
            this.LblFromDate.TabIndex = 9;
            this.LblFromDate.Text = "From Date :";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(781, 19);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.ReadOnly = true;
            this.TxtToDate.Size = new System.Drawing.Size(91, 21);
            this.TxtToDate.TabIndex = 14;
            this.TxtToDate.TabStop = false;
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Leave += new System.EventHandler(this.TxtToDate_Leave);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.Location = new System.Drawing.Point(720, 22);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(56, 15);
            this.LblToDate.TabIndex = 15;
            this.LblToDate.Text = "To Date :";
            // 
            // TxtBalance
            // 
            this.TxtBalance.BackColor = System.Drawing.Color.White;
            this.TxtBalance.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBalance.Location = new System.Drawing.Point(812, 51);
            this.TxtBalance.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtBalance.Name = "TxtBalance";
            this.TxtBalance.Size = new System.Drawing.Size(91, 21);
            this.TxtBalance.TabIndex = 1;
            this.TxtBalance.Tag = "S Bank Balance";
            this.TxtBalance.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtBalance.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBalance_KeyPress);
            // 
            // TxtAccountName
            // 
            this.TxtAccountName.BackColor = System.Drawing.Color.White;
            this.TxtAccountName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountName.Location = new System.Drawing.Point(129, 19);
            this.TxtAccountName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountName.Name = "TxtAccountName";
            this.TxtAccountName.ReadOnly = true;
            this.TxtAccountName.Size = new System.Drawing.Size(228, 21);
            this.TxtAccountName.TabIndex = 1;
            this.TxtAccountName.TabStop = false;
            this.TxtAccountName.Tag = "S Paid By";
            // 
            // TxtAccountCode
            // 
            this.TxtAccountCode.BackColor = System.Drawing.Color.White;
            this.TxtAccountCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountCode.Location = new System.Drawing.Point(56, 19);
            this.TxtAccountCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountCode.Name = "TxtAccountCode";
            this.TxtAccountCode.ReadOnly = true;
            this.TxtAccountCode.Size = new System.Drawing.Size(74, 21);
            this.TxtAccountCode.TabIndex = 0;
            this.TxtAccountCode.Tag = "S Paid By";
            this.TxtAccountCode.DoubleClick += new System.EventHandler(this.TxtAccountCode_DoubleClick);
            this.TxtAccountCode.Enter += new System.EventHandler(this.TxtAccountCode_Enter);
            this.TxtAccountCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccountCode_KeyDown);
            this.TxtAccountCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccountCode_KeyPress);
            this.TxtAccountCode.Leave += new System.EventHandler(this.TxtAccountCode_Leave);
            // 
            // LblBalanceAmount
            // 
            this.LblBalanceAmount.AutoSize = true;
            this.LblBalanceAmount.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblBalanceAmount.Location = new System.Drawing.Point(721, 55);
            this.LblBalanceAmount.Name = "LblBalanceAmount";
            this.LblBalanceAmount.Size = new System.Drawing.Size(89, 15);
            this.LblBalanceAmount.TabIndex = 13;
            this.LblBalanceAmount.Text = "Bank Balance :";
            // 
            // LblPaidBy
            // 
            this.LblPaidBy.AutoSize = true;
            this.LblPaidBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPaidBy.Location = new System.Drawing.Point(12, 21);
            this.LblPaidBy.Name = "LblPaidBy";
            this.LblPaidBy.Size = new System.Drawing.Size(41, 15);
            this.LblPaidBy.TabIndex = 8;
            this.LblPaidBy.Text = "Bank :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(925, 470);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(163, 15);
            this.label1.TabIndex = 273;
            this.label1.Text = "Previous Day Bank Balance :";
            this.label1.Visible = false;
            // 
            // txtPreviousDayBalance
            // 
            this.txtPreviousDayBalance.BackColor = System.Drawing.Color.White;
            this.txtPreviousDayBalance.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPreviousDayBalance.Location = new System.Drawing.Point(997, 487);
            this.txtPreviousDayBalance.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtPreviousDayBalance.Name = "txtPreviousDayBalance";
            this.txtPreviousDayBalance.Size = new System.Drawing.Size(91, 21);
            this.txtPreviousDayBalance.TabIndex = 274;
            this.txtPreviousDayBalance.Tag = "";
            this.txtPreviousDayBalance.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.txtPreviousDayBalance.Visible = false;
            this.txtPreviousDayBalance.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtPreviousDayBalance_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(1104, 274);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 275;
            this.label2.Text = "*";
            this.label2.Visible = false;
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(552, 19);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.ReadOnly = true;
            this.TxtFromDate.Size = new System.Drawing.Size(81, 21);
            this.TxtFromDate.TabIndex = 20;
            this.TxtFromDate.TabStop = false;
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnPdfExport);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.ChkReconciled);
            this.groupBox1.Controls.Add(this.LblReceivedHelp);
            this.groupBox1.Controls.Add(this.TxtAccountName);
            this.groupBox1.Controls.Add(this.TxtAccountCode);
            this.groupBox1.Controls.Add(this.LblPaidBy);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblBalanceAmount);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.TxtBalance);
            this.groupBox1.Controls.Add(this.TxtToDate);
            this.groupBox1.Controls.Add(this.TxtFromDate);
            this.groupBox1.Location = new System.Drawing.Point(5, -5);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1256, 48);
            this.groupBox1.TabIndex = 286;
            this.groupBox1.TabStop = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(1147, 14);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 445;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnPdfExport
            // 
            this.BtnPdfExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPdfExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnPdfExport.Image")));
            this.BtnPdfExport.Location = new System.Drawing.Point(1147, 14);
            this.BtnPdfExport.Name = "BtnPdfExport";
            this.BtnPdfExport.Size = new System.Drawing.Size(33, 28);
            this.BtnPdfExport.TabIndex = 447;
            this.BtnPdfExport.Visible = false;
            this.BtnPdfExport.Click += new System.EventHandler(this.BtnPdfExport_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1109, 14);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 446;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(1066, 14);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 89;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // ChkReconciled
            // 
            this.ChkReconciled.AutoSize = true;
            this.ChkReconciled.Location = new System.Drawing.Point(884, 19);
            this.ChkReconciled.Name = "ChkReconciled";
            this.ChkReconciled.Size = new System.Drawing.Size(88, 19);
            this.ChkReconciled.TabIndex = 88;
            this.ChkReconciled.Text = "Reconciled";
            this.ChkReconciled.UseVisualStyleBackColor = true;
            this.ChkReconciled.CheckedChanged += new System.EventHandler(this.ChkReconciled_CheckedChanged);
            // 
            // LblReceivedHelp
            // 
            this.LblReceivedHelp.AutoSize = true;
            this.LblReceivedHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReceivedHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblReceivedHelp.Location = new System.Drawing.Point(362, 21);
            this.LblReceivedHelp.Name = "LblReceivedHelp";
            this.LblReceivedHelp.Size = new System.Drawing.Size(105, 15);
            this.LblReceivedHelp.TabIndex = 87;
            this.LblReceivedHelp.Text = "Press F1 For Help";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.TxtCashinHand);
            this.groupBox2.Controls.Add(this.label11);
            this.groupBox2.Controls.Add(this.FlxGrdRecon);
            this.groupBox2.Controls.Add(this.txtReceiptPnd);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.txtBalanceAsperBank);
            this.groupBox2.Controls.Add(this.TxtTotalReceipts);
            this.groupBox2.Controls.Add(this.label10);
            this.groupBox2.Controls.Add(this.label7);
            this.groupBox2.Controls.Add(this.TxtTotalPayments);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.label8);
            this.groupBox2.Controls.Add(this.label9);
            this.groupBox2.Controls.Add(this.TxtDifferenceAmt);
            this.groupBox2.Controls.Add(this.txtPreviousDayBalance);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.txtPaymentPend);
            this.groupBox2.Controls.Add(this.txtLedgerBalance);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.label5);
            this.groupBox2.Location = new System.Drawing.Point(6, 43);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1255, 533);
            this.groupBox2.TabIndex = 287;
            this.groupBox2.TabStop = false;
            // 
            // TxtCashinHand
            // 
            this.TxtCashinHand.BackColor = System.Drawing.Color.White;
            this.TxtCashinHand.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCashinHand.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCashinHand.Location = new System.Drawing.Point(1092, 436);
            this.TxtCashinHand.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCashinHand.Name = "TxtCashinHand";
            this.TxtCashinHand.ReadOnly = true;
            this.TxtCashinHand.Size = new System.Drawing.Size(105, 21);
            this.TxtCashinHand.TabIndex = 289;
            this.TxtCashinHand.TabStop = false;
            this.TxtCashinHand.Tag = "";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(986, 438);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(102, 15);
            this.label11.TabIndex = 290;
            this.label11.Text = "Cheque in Hand :";
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Voucher No";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmBRSReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1267, 580);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.c1NumericEdit1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBRSReport";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "BRS";
            this.Activated += new System.EventHandler(this.FrmBRSReport_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCashPayments_FormClosing);
            this.Load += new System.EventHandler(this.FrmCashPayments_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCashPayments_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.c1NumericEdit1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRecon)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private C1.Win.C1Input.C1NumericEdit c1NumericEdit1;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdRecon;
        private System.Windows.Forms.TextBox txtBalanceAsperBank;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox txtReceiptPnd;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox txtPaymentPend;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox txtLedgerBalance;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtDifferenceAmt;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtTotalPayments;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtTotalReceipts;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.TextBox TxtBalance;
        private System.Windows.Forms.TextBox TxtAccountName;
        private System.Windows.Forms.TextBox TxtAccountCode;
        private System.Windows.Forms.Label LblBalanceAmount;
        private System.Windows.Forms.Label LblPaidBy;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtPreviousDayBalance;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label LblReceivedHelp;
        private System.Windows.Forms.CheckBox ChkReconciled;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.TextBox TxtCashinHand;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Button BtnPdfExport;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
    }
}