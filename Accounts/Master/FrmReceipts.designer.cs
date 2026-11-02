namespace SWOT_MFG
{
    partial class FrmReceipts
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmReceipts));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.TbAdd = new System.Windows.Forms.TabPage();
            this.TxtTDSPer = new System.Windows.Forms.TextBox();
            this.TxtTDSPer12 = new System.Windows.Forms.Label();
            this.TxtFilePath = new System.Windows.Forms.TextBox();
            this.label57 = new System.Windows.Forms.Label();
            this.BtnAutoGen = new System.Windows.Forms.Button();
            this.label13 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.LblPayType = new System.Windows.Forms.Label();
            this.LblPartyName = new System.Windows.Forms.Label();
            this.LblParty = new System.Windows.Forms.Label();
            this.LblPayDate = new System.Windows.Forms.Label();
            this.LblPayment = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtBalanceAmount = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtTotalAmount = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtNarration = new System.Windows.Forms.TextBox();
            this.FlxReceipt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Btn1Cancel = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label12 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.LblCheque = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtBankName = new System.Windows.Forms.TextBox();
            this.LblUTR = new System.Windows.Forms.Label();
            this.TxtChequeNo = new System.Windows.Forms.TextBox();
            this.CmbReceiptType = new System.Windows.Forms.ComboBox();
            this.LblReceiptType = new System.Windows.Forms.Label();
            this.LblCustName = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.label41 = new System.Windows.Forms.Label();
            this.LblInvDt = new System.Windows.Forms.Label();
            this.TxtReceiptDate = new System.Windows.Forms.DateTimePicker();
            this.LblInvNo = new System.Windows.Forms.Label();
            this.TxtReceiptNo = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label40 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TbEdit = new System.Windows.Forms.TabPage();
            this.LblsPartyName = new System.Windows.Forms.Label();
            this.LblsPayno = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtsCusName = new System.Windows.Forms.TextBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowall = new System.Windows.Forms.Button();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.label7 = new System.Windows.Forms.Label();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtSbillNo = new System.Windows.Forms.TextBox();
            this.LblsCustcode = new System.Windows.Forms.Label();
            this.TxtSCustCode = new System.Windows.Forms.TextBox();
            this.LblSReceipt = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.FlxSReceipt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.TxtFindPartNo = new System.Windows.Forms.TextBox();
            this.LblFindPartNo = new System.Windows.Forms.Label();
            this.tabControl1.SuspendLayout();
            this.TbAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxReceipt)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.TbEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSReceipt)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.TbAdd);
            this.tabControl1.Controls.Add(this.TbEdit);
            this.tabControl1.Location = new System.Drawing.Point(0, -3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(968, 550);
            this.tabControl1.TabIndex = 0;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // TbAdd
            // 
            this.TbAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbAdd.Controls.Add(this.TxtFindPartNo);
            this.TbAdd.Controls.Add(this.LblFindPartNo);
            this.TbAdd.Controls.Add(this.TxtTDSPer);
            this.TbAdd.Controls.Add(this.TxtTDSPer12);
            this.TbAdd.Controls.Add(this.TxtFilePath);
            this.TbAdd.Controls.Add(this.label57);
            this.TbAdd.Controls.Add(this.BtnAutoGen);
            this.TbAdd.Controls.Add(this.label13);
            this.TbAdd.Controls.Add(this.label10);
            this.TbAdd.Controls.Add(this.label6);
            this.TbAdd.Controls.Add(this.LblPayType);
            this.TbAdd.Controls.Add(this.LblPartyName);
            this.TbAdd.Controls.Add(this.LblParty);
            this.TbAdd.Controls.Add(this.LblPayDate);
            this.TbAdd.Controls.Add(this.LblPayment);
            this.TbAdd.Controls.Add(this.label5);
            this.TbAdd.Controls.Add(this.label4);
            this.TbAdd.Controls.Add(this.TxtBalanceAmount);
            this.TbAdd.Controls.Add(this.label3);
            this.TbAdd.Controls.Add(this.TxtTotalAmount);
            this.TbAdd.Controls.Add(this.label1);
            this.TbAdd.Controls.Add(this.TxtNarration);
            this.TbAdd.Controls.Add(this.FlxReceipt);
            this.TbAdd.Controls.Add(this.BtnSubmit);
            this.TbAdd.Controls.Add(this.Btn1Cancel);
            this.TbAdd.Controls.Add(this.groupBox1);
            this.TbAdd.Controls.Add(this.CmbReceiptType);
            this.TbAdd.Controls.Add(this.LblReceiptType);
            this.TbAdd.Controls.Add(this.LblCustName);
            this.TbAdd.Controls.Add(this.TxtCustName);
            this.TbAdd.Controls.Add(this.LblCustCode);
            this.TbAdd.Controls.Add(this.TxtCustCode);
            this.TbAdd.Controls.Add(this.TxtAccYear);
            this.TbAdd.Controls.Add(this.label41);
            this.TbAdd.Controls.Add(this.LblInvDt);
            this.TbAdd.Controls.Add(this.TxtReceiptDate);
            this.TbAdd.Controls.Add(this.LblInvNo);
            this.TbAdd.Controls.Add(this.TxtReceiptNo);
            this.TbAdd.Controls.Add(this.TxtLocationName);
            this.TbAdd.Controls.Add(this.label40);
            this.TbAdd.Controls.Add(this.TxtLocationCode);
            this.TbAdd.Location = new System.Drawing.Point(4, 22);
            this.TbAdd.Name = "TbAdd";
            this.TbAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TbAdd.Size = new System.Drawing.Size(960, 524);
            this.TbAdd.TabIndex = 0;
            this.TbAdd.Text = "Add";
            // 
            // TxtTDSPer
            // 
            this.TxtTDSPer.BackColor = System.Drawing.Color.LightGray;
            this.TxtTDSPer.Location = new System.Drawing.Point(115, 138);
            this.TxtTDSPer.Name = "TxtTDSPer";
            this.TxtTDSPer.ReadOnly = true;
            this.TxtTDSPer.Size = new System.Drawing.Size(109, 20);
            this.TxtTDSPer.TabIndex = 19720;
            // 
            // TxtTDSPer12
            // 
            this.TxtTDSPer12.AutoSize = true;
            this.TxtTDSPer12.Location = new System.Drawing.Point(16, 139);
            this.TxtTDSPer12.Name = "TxtTDSPer12";
            this.TxtTDSPer12.Size = new System.Drawing.Size(93, 13);
            this.TxtTDSPer12.TabIndex = 19719;
            this.TxtTDSPer12.Text = "TDS Percentage :";
            // 
            // TxtFilePath
            // 
            this.TxtFilePath.AcceptsReturn = true;
            this.TxtFilePath.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFilePath.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFilePath.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtFilePath.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFilePath.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFilePath.Location = new System.Drawing.Point(307, 100);
            this.TxtFilePath.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFilePath.MaxLength = 50;
            this.TxtFilePath.Name = "TxtFilePath";
            this.TxtFilePath.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtFilePath.Size = new System.Drawing.Size(148, 21);
            this.TxtFilePath.TabIndex = 19717;
            // 
            // label57
            // 
            this.label57.AutoSize = true;
            this.label57.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label57.Cursor = System.Windows.Forms.Cursors.Default;
            this.label57.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label57.ForeColor = System.Drawing.Color.Black;
            this.label57.Location = new System.Drawing.Point(246, 102);
            this.label57.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label57.Name = "label57";
            this.label57.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label57.Size = new System.Drawing.Size(61, 15);
            this.label57.TabIndex = 19718;
            this.label57.Text = "File Path :";
            // 
            // BtnAutoGen
            // 
            this.BtnAutoGen.BackColor = System.Drawing.Color.White;
            this.BtnAutoGen.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnAutoGen.BackgroundImage")));
            this.BtnAutoGen.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnAutoGen.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnAutoGen.ForeColor = System.Drawing.Color.White;
            this.BtnAutoGen.Location = new System.Drawing.Point(458, 94);
            this.BtnAutoGen.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnAutoGen.Name = "BtnAutoGen";
            this.BtnAutoGen.Size = new System.Drawing.Size(79, 38);
            this.BtnAutoGen.TabIndex = 19716;
            this.BtnAutoGen.Text = "&Excel Upload";
            this.BtnAutoGen.UseVisualStyleBackColor = false;
            this.BtnAutoGen.Click += new System.EventHandler(this.BtnAutoGen_Click);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(773, 493);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(112, 15);
            this.label13.TabIndex = 377;
            this.label13.Text = " * Mandatory Fields";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(266, 78);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(12, 15);
            this.label10.TabIndex = 374;
            this.label10.Text = "*";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(229, 111);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 373;
            this.label6.Text = "*";
            // 
            // LblPayType
            // 
            this.LblPayType.AutoSize = true;
            this.LblPayType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPayType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPayType.Location = new System.Drawing.Point(19, 110);
            this.LblPayType.Name = "LblPayType";
            this.LblPayType.Size = new System.Drawing.Size(90, 15);
            this.LblPayType.TabIndex = 372;
            this.LblPayType.Text = "Payment Type :";
            this.LblPayType.Visible = false;
            // 
            // LblPartyName
            // 
            this.LblPartyName.AutoSize = true;
            this.LblPartyName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPartyName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPartyName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPartyName.Location = new System.Drawing.Point(526, 43);
            this.LblPartyName.Name = "LblPartyName";
            this.LblPartyName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPartyName.Size = new System.Drawing.Size(76, 15);
            this.LblPartyName.TabIndex = 371;
            this.LblPartyName.Text = "Party Name :";
            this.LblPartyName.Visible = false;
            // 
            // LblParty
            // 
            this.LblParty.AutoSize = true;
            this.LblParty.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblParty.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblParty.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblParty.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblParty.Location = new System.Drawing.Point(37, 77);
            this.LblParty.Name = "LblParty";
            this.LblParty.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblParty.Size = new System.Drawing.Size(72, 15);
            this.LblParty.TabIndex = 370;
            this.LblParty.Text = "Party Code :";
            this.LblParty.Visible = false;
            // 
            // LblPayDate
            // 
            this.LblPayDate.AutoSize = true;
            this.LblPayDate.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPayDate.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPayDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPayDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPayDate.Location = new System.Drawing.Point(514, 13);
            this.LblPayDate.Name = "LblPayDate";
            this.LblPayDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPayDate.Size = new System.Drawing.Size(88, 15);
            this.LblPayDate.TabIndex = 369;
            this.LblPayDate.Text = "Payment Date :";
            this.LblPayDate.TextAlign = System.Drawing.ContentAlignment.TopRight;
            this.LblPayDate.Visible = false;
            // 
            // LblPayment
            // 
            this.LblPayment.AutoSize = true;
            this.LblPayment.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblPayment.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPayment.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPayment.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblPayment.Location = new System.Drawing.Point(31, 43);
            this.LblPayment.Name = "LblPayment";
            this.LblPayment.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPayment.Size = new System.Drawing.Size(78, 15);
            this.LblPayment.TabIndex = 368;
            this.LblPayment.Text = "Payment No :";
            this.LblPayment.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(282, 77);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(58, 15);
            this.label5.TabIndex = 367;
            this.label5.Text = "Press F1 ";
            this.label5.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(632, 420);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(102, 15);
            this.label4.TabIndex = 366;
            this.label4.Text = "Balance Amount :";
            // 
            // TxtBalanceAmount
            // 
            this.TxtBalanceAmount.AcceptsReturn = true;
            this.TxtBalanceAmount.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBalanceAmount.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBalanceAmount.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtBalanceAmount.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBalanceAmount.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtBalanceAmount.Location = new System.Drawing.Point(737, 418);
            this.TxtBalanceAmount.MaxLength = 25;
            this.TxtBalanceAmount.Name = "TxtBalanceAmount";
            this.TxtBalanceAmount.ReadOnly = true;
            this.TxtBalanceAmount.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtBalanceAmount.Size = new System.Drawing.Size(147, 23);
            this.TxtBalanceAmount.TabIndex = 365;
            this.TxtBalanceAmount.Tag = "";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(649, 385);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(85, 15);
            this.label3.TabIndex = 364;
            this.label3.Text = "Total Amount :";
            // 
            // TxtTotalAmount
            // 
            this.TxtTotalAmount.AcceptsReturn = true;
            this.TxtTotalAmount.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTotalAmount.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalAmount.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTotalAmount.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalAmount.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtTotalAmount.Location = new System.Drawing.Point(737, 381);
            this.TxtTotalAmount.MaxLength = 25;
            this.TxtTotalAmount.Name = "TxtTotalAmount";
            this.TxtTotalAmount.ReadOnly = true;
            this.TxtTotalAmount.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTotalAmount.Size = new System.Drawing.Size(147, 23);
            this.TxtTotalAmount.TabIndex = 363;
            this.TxtTotalAmount.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(43, 387);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(66, 15);
            this.label1.TabIndex = 362;
            this.label1.Text = "Narration :";
            // 
            // TxtNarration
            // 
            this.TxtNarration.AcceptsReturn = true;
            this.TxtNarration.BackColor = System.Drawing.SystemColors.Window;
            this.TxtNarration.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtNarration.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtNarration.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNarration.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtNarration.Location = new System.Drawing.Point(115, 385);
            this.TxtNarration.Multiline = true;
            this.TxtNarration.Name = "TxtNarration";
            this.TxtNarration.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtNarration.Size = new System.Drawing.Size(334, 70);
            this.TxtNarration.TabIndex = 361;
            this.TxtNarration.Tag = "";
            // 
            // FlxReceipt
            // 
            this.FlxReceipt.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxReceipt.ColumnInfo = resources.GetString("FlxReceipt.ColumnInfo");
            this.FlxReceipt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxReceipt.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxReceipt.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxReceipt.Location = new System.Drawing.Point(9, 163);
            this.FlxReceipt.Name = "FlxReceipt";
            this.FlxReceipt.Rows.Count = 1;
            this.FlxReceipt.Rows.DefaultSize = 20;
            this.FlxReceipt.Size = new System.Drawing.Size(897, 212);
            this.FlxReceipt.StyleInfo = resources.GetString("FlxReceipt.StyleInfo");
            this.FlxReceipt.TabIndex = 360;
            this.FlxReceipt.Tag = "";
            this.FlxReceipt.LeaveCell += new System.EventHandler(this.FlxReceipt_LeaveCell);
            this.FlxReceipt.Leave += new System.EventHandler(this.FlxReceipt_Leave);
            this.FlxReceipt.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxReceipt_MouseClick);
            this.FlxReceipt.Validated += new System.EventHandler(this.FlxReceipt_Validated);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(367, 476);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(90, 32);
            this.BtnSubmit.TabIndex = 358;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Btn1Cancel
            // 
            this.Btn1Cancel.BackColor = System.Drawing.Color.White;
            this.Btn1Cancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Btn1Cancel.BackgroundImage")));
            this.Btn1Cancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Btn1Cancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btn1Cancel.ForeColor = System.Drawing.Color.White;
            this.Btn1Cancel.Location = new System.Drawing.Point(458, 476);
            this.Btn1Cancel.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.Btn1Cancel.Name = "Btn1Cancel";
            this.Btn1Cancel.Size = new System.Drawing.Size(90, 32);
            this.Btn1Cancel.TabIndex = 359;
            this.Btn1Cancel.Text = "&Cancel";
            this.Btn1Cancel.UseVisualStyleBackColor = false;
            this.Btn1Cancel.Click += new System.EventHandler(this.Btn1Cancel_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.LblCheque);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtBankName);
            this.groupBox1.Controls.Add(this.LblUTR);
            this.groupBox1.Controls.Add(this.TxtChequeNo);
            this.groupBox1.Location = new System.Drawing.Point(569, 77);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(376, 76);
            this.groupBox1.TabIndex = 356;
            this.groupBox1.TabStop = false;
            this.groupBox1.Visible = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(359, 48);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(12, 15);
            this.label12.TabIndex = 376;
            this.label12.Text = "*";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(252, 17);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(12, 15);
            this.label11.TabIndex = 375;
            this.label11.Text = "*";
            // 
            // LblCheque
            // 
            this.LblCheque.AutoSize = true;
            this.LblCheque.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCheque.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCheque.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCheque.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCheque.Location = new System.Drawing.Point(24, 17);
            this.LblCheque.Name = "LblCheque";
            this.LblCheque.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCheque.Size = new System.Drawing.Size(71, 15);
            this.LblCheque.TabIndex = 359;
            this.LblCheque.Text = "Cheque No :";
            this.LblCheque.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(21, 48);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(74, 15);
            this.label2.TabIndex = 358;
            this.label2.Text = "Bank Name :";
            // 
            // TxtBankName
            // 
            this.TxtBankName.AcceptsReturn = true;
            this.TxtBankName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBankName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBankName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtBankName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBankName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtBankName.Location = new System.Drawing.Point(99, 45);
            this.TxtBankName.Name = "TxtBankName";
            this.TxtBankName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtBankName.Size = new System.Drawing.Size(254, 23);
            this.TxtBankName.TabIndex = 357;
            this.TxtBankName.Tag = "";
            // 
            // LblUTR
            // 
            this.LblUTR.AutoSize = true;
            this.LblUTR.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblUTR.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblUTR.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblUTR.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblUTR.Location = new System.Drawing.Point(41, 17);
            this.LblUTR.Name = "LblUTR";
            this.LblUTR.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblUTR.Size = new System.Drawing.Size(54, 15);
            this.LblUTR.TabIndex = 358;
            this.LblUTR.Text = "UTR NO :";
            this.LblUTR.Visible = false;
            // 
            // TxtChequeNo
            // 
            this.TxtChequeNo.AcceptsReturn = true;
            this.TxtChequeNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtChequeNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtChequeNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtChequeNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtChequeNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtChequeNo.Location = new System.Drawing.Point(99, 13);
            this.TxtChequeNo.MaxLength = 25;
            this.TxtChequeNo.Name = "TxtChequeNo";
            this.TxtChequeNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtChequeNo.Size = new System.Drawing.Size(147, 23);
            this.TxtChequeNo.TabIndex = 357;
            this.TxtChequeNo.Tag = "";
            // 
            // CmbReceiptType
            // 
            this.CmbReceiptType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbReceiptType.FormattingEnabled = true;
            this.CmbReceiptType.Items.AddRange(new object[] {
            "Cash",
            "Cheque",
            "NEFT",
            "Adjustment"});
            this.CmbReceiptType.Location = new System.Drawing.Point(115, 107);
            this.CmbReceiptType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbReceiptType.Name = "CmbReceiptType";
            this.CmbReceiptType.Size = new System.Drawing.Size(109, 23);
            this.CmbReceiptType.TabIndex = 354;
            this.CmbReceiptType.Tag = "S Receipt Type";
            this.CmbReceiptType.SelectedIndexChanged += new System.EventHandler(this.CmbReceiptType_SelectedIndexChanged);
            // 
            // LblReceiptType
            // 
            this.LblReceiptType.AutoSize = true;
            this.LblReceiptType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReceiptType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblReceiptType.Location = new System.Drawing.Point(25, 110);
            this.LblReceiptType.Name = "LblReceiptType";
            this.LblReceiptType.Size = new System.Drawing.Size(84, 15);
            this.LblReceiptType.TabIndex = 355;
            this.LblReceiptType.Text = "Receipt Type :";
            this.LblReceiptType.Visible = false;
            // 
            // LblCustName
            // 
            this.LblCustName.AutoSize = true;
            this.LblCustName.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCustName.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustName.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustName.Location = new System.Drawing.Point(503, 43);
            this.LblCustName.Name = "LblCustName";
            this.LblCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustName.Size = new System.Drawing.Size(99, 15);
            this.LblCustName.TabIndex = 353;
            this.LblCustName.Text = "Customer Name :";
            this.LblCustName.Visible = false;
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustName.Location = new System.Drawing.Point(606, 40);
            this.TxtCustName.MaxLength = 1000;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustName.Size = new System.Drawing.Size(254, 23);
            this.TxtCustName.TabIndex = 352;
            this.TxtCustName.Tag = "";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(14, 77);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(95, 15);
            this.LblCustCode.TabIndex = 351;
            this.LblCustCode.Text = "Customer Code :";
            this.LblCustCode.Visible = false;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.AcceptsReturn = true;
            this.TxtCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(115, 73);
            this.TxtCustCode.MaxLength = 1000;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(147, 23);
            this.TxtCustCode.TabIndex = 350;
            this.TxtCustCode.Tag = "S Customer Code";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(238, 40);
            this.TxtAccYear.MaxLength = 7;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(115, 23);
            this.TxtAccYear.TabIndex = 349;
            this.TxtAccYear.TabStop = false;
            this.TxtAccYear.Tag = "";
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.ForeColor = System.Drawing.Color.Blue;
            this.label41.Location = new System.Drawing.Point(424, 11);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(58, 15);
            this.label41.TabIndex = 348;
            this.label41.Text = "Press F1 ";
            this.label41.Visible = false;
            // 
            // LblInvDt
            // 
            this.LblInvDt.AutoSize = true;
            this.LblInvDt.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInvDt.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblInvDt.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvDt.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblInvDt.Location = new System.Drawing.Point(521, 13);
            this.LblInvDt.Name = "LblInvDt";
            this.LblInvDt.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblInvDt.Size = new System.Drawing.Size(81, 15);
            this.LblInvDt.TabIndex = 347;
            this.LblInvDt.Text = "Receipt Date :";
            this.LblInvDt.TextAlign = System.Drawing.ContentAlignment.TopRight;
            this.LblInvDt.Visible = false;
            // 
            // TxtReceiptDate
            // 
            this.TxtReceiptDate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReceiptDate.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.TxtReceiptDate.Location = new System.Drawing.Point(608, 9);
            this.TxtReceiptDate.Name = "TxtReceiptDate";
            this.TxtReceiptDate.Size = new System.Drawing.Size(110, 23);
            this.TxtReceiptDate.TabIndex = 346;
            this.TxtReceiptDate.ValueChanged += new System.EventHandler(this.TxtReceiptDate_ValueChanged);
            // 
            // LblInvNo
            // 
            this.LblInvNo.AutoSize = true;
            this.LblInvNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInvNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblInvNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblInvNo.Location = new System.Drawing.Point(38, 42);
            this.LblInvNo.Name = "LblInvNo";
            this.LblInvNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblInvNo.Size = new System.Drawing.Size(71, 15);
            this.LblInvNo.TabIndex = 344;
            this.LblInvNo.Text = "Receipt No :";
            this.LblInvNo.Visible = false;
            // 
            // TxtReceiptNo
            // 
            this.TxtReceiptNo.AcceptsReturn = true;
            this.TxtReceiptNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtReceiptNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReceiptNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtReceiptNo.Enabled = false;
            this.TxtReceiptNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtReceiptNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtReceiptNo.Location = new System.Drawing.Point(115, 40);
            this.TxtReceiptNo.MaxLength = 7;
            this.TxtReceiptNo.Name = "TxtReceiptNo";
            this.TxtReceiptNo.ReadOnly = true;
            this.TxtReceiptNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtReceiptNo.Size = new System.Drawing.Size(124, 23);
            this.TxtReceiptNo.TabIndex = 343;
            this.TxtReceiptNo.TabStop = false;
            this.TxtReceiptNo.Tag = "";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(194, 8);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(224, 21);
            this.TxtLocationName.TabIndex = 341;
            this.TxtLocationName.TabStop = false;
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.Location = new System.Drawing.Point(49, 10);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(60, 15);
            this.label40.TabIndex = 342;
            this.label40.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(115, 8);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 340;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // TbEdit
            // 
            this.TbEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TbEdit.Controls.Add(this.LblsPartyName);
            this.TbEdit.Controls.Add(this.LblsPayno);
            this.TbEdit.Controls.Add(this.label9);
            this.TbEdit.Controls.Add(this.label8);
            this.TbEdit.Controls.Add(this.TxtsCusName);
            this.TbEdit.Controls.Add(this.BtnGet);
            this.TbEdit.Controls.Add(this.BtnShowall);
            this.TbEdit.Controls.Add(this.DTP4);
            this.TbEdit.Controls.Add(this.label7);
            this.TbEdit.Controls.Add(this.DTP3);
            this.TbEdit.Controls.Add(this.TxtSbillNo);
            this.TbEdit.Controls.Add(this.LblsCustcode);
            this.TbEdit.Controls.Add(this.TxtSCustCode);
            this.TbEdit.Controls.Add(this.LblSReceipt);
            this.TbEdit.Controls.Add(this.LblFrom);
            this.TbEdit.Controls.Add(this.FlxSReceipt);
            this.TbEdit.Location = new System.Drawing.Point(4, 22);
            this.TbEdit.Name = "TbEdit";
            this.TbEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TbEdit.Size = new System.Drawing.Size(960, 524);
            this.TbEdit.TabIndex = 1;
            this.TbEdit.Text = "Edit";
            // 
            // LblsPartyName
            // 
            this.LblsPartyName.AutoSize = true;
            this.LblsPartyName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblsPartyName.Location = new System.Drawing.Point(383, 9);
            this.LblsPartyName.Name = "LblsPartyName";
            this.LblsPartyName.Size = new System.Drawing.Size(76, 15);
            this.LblsPartyName.TabIndex = 6790;
            this.LblsPartyName.Tag = "";
            this.LblsPartyName.Text = "Party Name :";
            this.LblsPartyName.Visible = false;
            // 
            // LblsPayno
            // 
            this.LblsPayno.AutoSize = true;
            this.LblsPayno.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblsPayno.Location = new System.Drawing.Point(29, 10);
            this.LblsPayno.Name = "LblsPayno";
            this.LblsPayno.Size = new System.Drawing.Size(78, 15);
            this.LblsPayno.TabIndex = 6789;
            this.LblsPayno.Tag = "";
            this.LblsPayno.Text = "Payment No :";
            this.LblsPayno.Visible = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(605, 9);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(58, 15);
            this.label9.TabIndex = 6788;
            this.label9.Text = "Press F1 ";
            this.label9.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(253, 9);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(58, 15);
            this.label8.TabIndex = 6787;
            this.label8.Text = "Press F1 ";
            this.label8.Visible = false;
            // 
            // TxtsCusName
            // 
            this.TxtsCusName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtsCusName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsCusName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsCusName.Location = new System.Drawing.Point(463, 5);
            this.TxtsCusName.MaxLength = 100;
            this.TxtsCusName.Name = "TxtsCusName";
            this.TxtsCusName.Size = new System.Drawing.Size(136, 23);
            this.TxtsCusName.TabIndex = 6786;
            this.TxtsCusName.Tag = "";
            this.TxtsCusName.DoubleClick += new System.EventHandler(this.TxtsCusName_DoubleClick);
            this.TxtsCusName.Enter += new System.EventHandler(this.TxtsCusName_Enter);
            this.TxtsCusName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsCusName_KeyDown);
            this.TxtsCusName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsCusName_KeyPress);
            this.TxtsCusName.Leave += new System.EventHandler(this.TxtsCusName_Leave);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(802, 12);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(82, 32);
            this.BtnGet.TabIndex = 6785;
            this.BtnGet.Text = "&Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnShowall
            // 
            this.BtnShowall.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnShowall.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowall.BackgroundImage")));
            this.BtnShowall.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowall.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowall.ForeColor = System.Drawing.Color.White;
            this.BtnShowall.Location = new System.Drawing.Point(702, 12);
            this.BtnShowall.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnShowall.Name = "BtnShowall";
            this.BtnShowall.Size = new System.Drawing.Size(92, 32);
            this.BtnShowall.TabIndex = 6784;
            this.BtnShowall.Text = "Show &All";
            this.BtnShowall.UseVisualStyleBackColor = false;
            this.BtnShowall.Click += new System.EventHandler(this.BtnShowall_Click);
            // 
            // DTP4
            // 
            this.DTP4.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP4.Location = new System.Drawing.Point(463, 36);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(112, 20);
            this.DTP4.TabIndex = 6783;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(403, 37);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(56, 15);
            this.label7.TabIndex = 6782;
            this.label7.Text = "To Date :";
            // 
            // DTP3
            // 
            this.DTP3.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP3.Location = new System.Drawing.Point(111, 34);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(112, 20);
            this.DTP3.TabIndex = 6781;
            // 
            // TxtSbillNo
            // 
            this.TxtSbillNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSbillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSbillNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSbillNo.Location = new System.Drawing.Point(111, 5);
            this.TxtSbillNo.MaxLength = 100;
            this.TxtSbillNo.Name = "TxtSbillNo";
            this.TxtSbillNo.Size = new System.Drawing.Size(136, 23);
            this.TxtSbillNo.TabIndex = 6780;
            this.TxtSbillNo.Tag = "";
            this.TxtSbillNo.DoubleClick += new System.EventHandler(this.TxtSbillNo_DoubleClick);
            this.TxtSbillNo.Enter += new System.EventHandler(this.TxtSbillNo_Enter);
            this.TxtSbillNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSbillNo_KeyDown);
            this.TxtSbillNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSbillNo_KeyPress);
            this.TxtSbillNo.Leave += new System.EventHandler(this.TxtSbillNo_Leave);
            // 
            // LblsCustcode
            // 
            this.LblsCustcode.AutoSize = true;
            this.LblsCustcode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblsCustcode.Location = new System.Drawing.Point(367, 9);
            this.LblsCustcode.Name = "LblsCustcode";
            this.LblsCustcode.Size = new System.Drawing.Size(92, 15);
            this.LblsCustcode.TabIndex = 6779;
            this.LblsCustcode.Tag = "";
            this.LblsCustcode.Text = "CustomerCode :";
            this.LblsCustcode.Visible = false;
            // 
            // TxtSCustCode
            // 
            this.TxtSCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCustCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCustCode.Location = new System.Drawing.Point(463, 5);
            this.TxtSCustCode.MaxLength = 100;
            this.TxtSCustCode.Name = "TxtSCustCode";
            this.TxtSCustCode.Size = new System.Drawing.Size(136, 23);
            this.TxtSCustCode.TabIndex = 6778;
            this.TxtSCustCode.Tag = "";
            // 
            // LblSReceipt
            // 
            this.LblSReceipt.AutoSize = true;
            this.LblSReceipt.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSReceipt.Location = new System.Drawing.Point(36, 9);
            this.LblSReceipt.Name = "LblSReceipt";
            this.LblSReceipt.Size = new System.Drawing.Size(71, 15);
            this.LblSReceipt.TabIndex = 6777;
            this.LblSReceipt.Tag = "";
            this.LblSReceipt.Text = "Receipt No :";
            this.LblSReceipt.Visible = false;
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(36, 35);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(71, 15);
            this.LblFrom.TabIndex = 6776;
            this.LblFrom.Text = "From Date :";
            // 
            // FlxSReceipt
            // 
            this.FlxSReceipt.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxSReceipt.AutoGenerateColumns = false;
            this.FlxSReceipt.ColumnInfo = resources.GetString("FlxSReceipt.ColumnInfo");
            this.FlxSReceipt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSReceipt.Location = new System.Drawing.Point(111, 77);
            this.FlxSReceipt.Name = "FlxSReceipt";
            this.FlxSReceipt.Rows.Count = 2;
            this.FlxSReceipt.Rows.DefaultSize = 20;
            this.FlxSReceipt.Size = new System.Drawing.Size(761, 402);
            this.FlxSReceipt.TabIndex = 441;
            this.FlxSReceipt.TabStop = false;
            this.FlxSReceipt.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSReceipt_MouseClick);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // TxtFindPartNo
            // 
            this.TxtFindPartNo.BackColor = System.Drawing.Color.White;
            this.TxtFindPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFindPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFindPartNo.Location = new System.Drawing.Point(339, 128);
            this.TxtFindPartNo.Name = "TxtFindPartNo";
            this.TxtFindPartNo.Size = new System.Drawing.Size(110, 23);
            this.TxtFindPartNo.TabIndex = 19730;
            this.TxtFindPartNo.Tag = "";
            this.TxtFindPartNo.TextChanged += new System.EventHandler(this.TxtFindPartNo_TextChanged);
            this.TxtFindPartNo.Leave += new System.EventHandler(this.TxtFindPartNo_Leave);
            // 
            // LblFindPartNo
            // 
            this.LblFindPartNo.AutoSize = true;
            this.LblFindPartNo.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFindPartNo.Location = new System.Drawing.Point(254, 133);
            this.LblFindPartNo.Name = "LblFindPartNo";
            this.LblFindPartNo.Size = new System.Drawing.Size(77, 15);
            this.LblFindPartNo.TabIndex = 19731;
            this.LblFindPartNo.Text = "Find Bill No :";
            // 
            // FrmReceipts
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(980, 555);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmReceipts";
            this.Text = "Receipts";
            this.Load += new System.EventHandler(this.FrmReceipts_Load);
            this.tabControl1.ResumeLayout(false);
            this.TbAdd.ResumeLayout(false);
            this.TbAdd.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxReceipt)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.TbEdit.ResumeLayout(false);
            this.TbEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSReceipt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage TbAdd;
        private System.Windows.Forms.TabPage TbEdit;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblInvNo;
        public System.Windows.Forms.TextBox TxtReceiptNo;
        public System.Windows.Forms.Label LblInvDt;
        private System.Windows.Forms.DateTimePicker TxtReceiptDate;
        private System.Windows.Forms.Label label41;
        public System.Windows.Forms.TextBox TxtAccYear;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtCustCode;
        public System.Windows.Forms.Label LblCustName;
        public System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.ComboBox CmbReceiptType;
        private System.Windows.Forms.Label LblReceiptType;
        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.Label LblCheque;
        public System.Windows.Forms.Label label2;
        public System.Windows.Forms.TextBox TxtBankName;
        public System.Windows.Forms.Label LblUTR;
        public System.Windows.Forms.TextBox TxtChequeNo;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button Btn1Cancel;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxReceipt;
        private System.Windows.Forms.Label label5;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.TextBox TxtBalanceAmount;
        public System.Windows.Forms.Label label3;
        public System.Windows.Forms.TextBox TxtTotalAmount;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtNarration;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSReceipt;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblSReceipt;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtSbillNo;
        private System.Windows.Forms.Label LblsCustcode;
        private System.Windows.Forms.TextBox TxtSCustCode;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShowall;
        private System.Windows.Forms.TextBox TxtsCusName;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.Label LblPartyName;
        public System.Windows.Forms.Label LblParty;
        public System.Windows.Forms.Label LblPayDate;
        public System.Windows.Forms.Label LblPayment;
        private System.Windows.Forms.Label LblPayType;
        private System.Windows.Forms.Label LblsPartyName;
        private System.Windows.Forms.Label LblsPayno;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label11;
        public System.Windows.Forms.TextBox TxtFilePath;
        public System.Windows.Forms.Label label57;
        private System.Windows.Forms.Button BtnAutoGen;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.TextBox TxtTDSPer;
        private System.Windows.Forms.Label TxtTDSPer12;
        private System.Windows.Forms.TextBox TxtFindPartNo;
        private System.Windows.Forms.Label LblFindPartNo;
    }
}