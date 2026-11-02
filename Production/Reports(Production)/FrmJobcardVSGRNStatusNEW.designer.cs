namespace SWOT_MFG
{
    partial class FrmJobcardVSGRNStatusNEW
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmJobcardVSGRNStatusNEW));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.LblSupplierCode = new System.Windows.Forms.Label();
            this.TxtSuppName = new System.Windows.Forms.TextBox();
            this.txtPartCode = new System.Windows.Forms.TextBox();
            this.c = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblHp2 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.txtInvoiceNo = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdPOFlx = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.PnlPopup = new System.Windows.Forms.Panel();
            this.BtnClose = new System.Windows.Forms.Button();
            this.GrdPopup = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.lblrpttype = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtJobCard = new System.Windows.Forms.TextBox();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbVendorType = new System.Windows.Forms.ComboBox();
            this.LbVendorType = new System.Windows.Forms.Label();
            this.cmbAccYear = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.textBox3 = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.textBox4 = new System.Windows.Forms.TextBox();
            this.textBox5 = new System.Windows.Forms.TextBox();
            this.textBox6 = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.textBox7 = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).BeginInit();
            this.PnlPopup.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPopup)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.SuspendLayout();
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(6, 61);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(69, 15);
            this.label6.TabIndex = 28;
            this.label6.Text = "Item Code :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(206, 61);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(176, 21);
            this.TxtItemName.TabIndex = 10;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.TextChanged += new System.EventHandler(this.TxtItemName_TextChanged);
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick_1);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter_1);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown_1);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress_1);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave_1);
            // 
            // LblSupplierCode
            // 
            this.LblSupplierCode.AutoSize = true;
            this.LblSupplierCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSupplierCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSupplierCode.Location = new System.Drawing.Point(28, 12);
            this.LblSupplierCode.Name = "LblSupplierCode";
            this.LblSupplierCode.Size = new System.Drawing.Size(52, 15);
            this.LblSupplierCode.TabIndex = 44;
            this.LblSupplierCode.Text = "Grn No :";
            // 
            // TxtSuppName
            // 
            this.TxtSuppName.BackColor = System.Drawing.Color.White;
            this.TxtSuppName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppName.Location = new System.Drawing.Point(82, 12);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.ReadOnly = true;
            this.TxtSuppName.Size = new System.Drawing.Size(176, 21);
            this.TxtSuppName.TabIndex = 12;
            this.TxtSuppName.Tag = "S Part Name";
            this.TxtSuppName.TextChanged += new System.EventHandler(this.TxtSuppName_TextChanged);
            this.TxtSuppName.DoubleClick += new System.EventHandler(this.TxtSuppName_DoubleClick);
            this.TxtSuppName.Enter += new System.EventHandler(this.TxtSuppName_Enter);
            this.TxtSuppName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSuppName_KeyDown);
            this.TxtSuppName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSuppName_KeyPress);
            this.TxtSuppName.Leave += new System.EventHandler(this.TxtSuppName_Leave);
            // 
            // txtPartCode
            // 
            this.txtPartCode.AcceptsReturn = true;
            this.txtPartCode.BackColor = System.Drawing.SystemColors.Window;
            this.txtPartCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPartCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtPartCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPartCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtPartCode.Location = new System.Drawing.Point(704, 64);
            this.txtPartCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtPartCode.MaxLength = 100;
            this.txtPartCode.Name = "txtPartCode";
            this.txtPartCode.ReadOnly = true;
            this.txtPartCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtPartCode.Size = new System.Drawing.Size(206, 21);
            this.txtPartCode.TabIndex = 2;
            this.txtPartCode.Tag = "S Location Name";
            this.txtPartCode.TextChanged += new System.EventHandler(this.TxtPoNo_TextChanged);
            this.txtPartCode.DoubleClick += new System.EventHandler(this.TxtPoNo_DoubleClick);
            this.txtPartCode.Enter += new System.EventHandler(this.TxtPoNo_Enter);
            this.txtPartCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPoNo_KeyDown);
            this.txtPartCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPoNo_KeyPress);
            this.txtPartCode.Leave += new System.EventHandler(this.TxtPoNo_Leave);
            // 
            // c
            // 
            this.c.AutoSize = true;
            this.c.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.c.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.c.Location = new System.Drawing.Point(634, 66);
            this.c.Name = "c";
            this.c.Size = new System.Drawing.Size(67, 15);
            this.c.TabIndex = 196;
            this.c.Text = "Part Code :";
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(306, 110);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblHp2
            // 
            this.LblHp2.AutoSize = true;
            this.LblHp2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHp2.Location = new System.Drawing.Point(915, 42);
            this.LblHp2.Name = "LblHp2";
            this.LblHp2.Size = new System.Drawing.Size(105, 15);
            this.LblHp2.TabIndex = 198;
            this.LblHp2.Text = "Press F1 For Help";
            this.LblHp2.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(82, 61);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(125, 21);
            this.TxtItemCode.TabIndex = 202;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.TextChanged += new System.EventHandler(this.TxtItemCode_TextChanged);
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(623, 38);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(70, 15);
            this.LblLocCode.TabIndex = 205;
            this.LblLocCode.Text = "Invoice No :";
            // 
            // txtInvoiceNo
            // 
            this.txtInvoiceNo.BackColor = System.Drawing.Color.White;
            this.txtInvoiceNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtInvoiceNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txtInvoiceNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtInvoiceNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txtInvoiceNo.Location = new System.Drawing.Point(704, 36);
            this.txtInvoiceNo.Margin = new System.Windows.Forms.Padding(4);
            this.txtInvoiceNo.MaxLength = 100;
            this.txtInvoiceNo.Name = "txtInvoiceNo";
            this.txtInvoiceNo.ReadOnly = true;
            this.txtInvoiceNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txtInvoiceNo.Size = new System.Drawing.Size(204, 21);
            this.txtInvoiceNo.TabIndex = 204;
            this.txtInvoiceNo.TabStop = false;
            this.txtInvoiceNo.Tag = "";
            this.txtInvoiceNo.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.txtInvoiceNo.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.txtInvoiceNo.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.txtInvoiceNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.txtInvoiceNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.txtInvoiceNo.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(264, 18);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 206;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(265, 42);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 221;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.WhiteSmoke;
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.Black;
            this.button2.Location = new System.Drawing.Point(1035, 18);
            this.button2.Margin = new System.Windows.Forms.Padding(4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(80, 27);
            this.button2.TabIndex = 213;
            this.button2.Text = "&Export";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.WhiteSmoke;
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1118, 18);
            this.button1.Margin = new System.Windows.Forms.Padding(4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(80, 27);
            this.button1.TabIndex = 200;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1034, 50);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(161, 27);
            this.BtnProcess.TabIndex = 13;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdPOFlx
            // 
            this.GrdPOFlx.BackColor = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorAlternate = System.Drawing.Color.White;
            this.GrdPOFlx.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdPOFlx.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdPOFlx.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdPOFlx.Cols = 26;
            this.GrdPOFlx.ColumnInfo = "26,1,0,0,0,100,Columns:";
            this.GrdPOFlx.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPOFlx.ForeColor = System.Drawing.Color.Black;
            this.GrdPOFlx.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdPOFlx.GridColor = System.Drawing.Color.Wheat;
            this.GrdPOFlx.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPOFlx.Location = new System.Drawing.Point(8, 142);
            this.GrdPOFlx.Name = "GrdPOFlx";
            this.GrdPOFlx.NodeClosedPicture = null;
            this.GrdPOFlx.NodeOpenPicture = null;
            this.GrdPOFlx.OutlineCol = -1;
            this.GrdPOFlx.Rows = 2;
            this.GrdPOFlx.Size = new System.Drawing.Size(823, 190);
            this.GrdPOFlx.StyleInfo = resources.GetString("GrdPOFlx.StyleInfo");
            this.GrdPOFlx.TabIndex = 222;
            this.GrdPOFlx.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdPOFlx.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPOFlx_KeyDown);
            // 
            // PnlPopup
            // 
            this.PnlPopup.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(224)))), ((int)(((byte)(192)))));
            this.PnlPopup.Controls.Add(this.BtnClose);
            this.PnlPopup.Controls.Add(this.GrdPopup);
            this.PnlPopup.Location = new System.Drawing.Point(326, 142);
            this.PnlPopup.Name = "PnlPopup";
            this.PnlPopup.Size = new System.Drawing.Size(408, 165);
            this.PnlPopup.TabIndex = 225;
            // 
            // BtnClose
            // 
            this.BtnClose.BackColor = System.Drawing.Color.Gainsboro;
            this.BtnClose.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnClose.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnClose.ForeColor = System.Drawing.Color.Black;
            this.BtnClose.Location = new System.Drawing.Point(170, 254);
            this.BtnClose.Margin = new System.Windows.Forms.Padding(4);
            this.BtnClose.Name = "BtnClose";
            this.BtnClose.Size = new System.Drawing.Size(80, 27);
            this.BtnClose.TabIndex = 226;
            this.BtnClose.Text = "&Close";
            this.BtnClose.UseVisualStyleBackColor = false;
            this.BtnClose.Click += new System.EventHandler(this.BtnClose_Click);
            // 
            // GrdPopup
            // 
            this.GrdPopup.BackColor = System.Drawing.Color.White;
            this.GrdPopup.BackColorAlternate = System.Drawing.Color.White;
            this.GrdPopup.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdPopup.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdPopup.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdPopup.Cols = 9;
            this.GrdPopup.ColumnInfo = "9,1,0,0,0,100,Columns:";
            this.GrdPopup.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPopup.ForeColor = System.Drawing.Color.Black;
            this.GrdPopup.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdPopup.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdPopup.GridColor = System.Drawing.Color.Wheat;
            this.GrdPopup.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPopup.Location = new System.Drawing.Point(6, 7);
            this.GrdPopup.Name = "GrdPopup";
            this.GrdPopup.NodeClosedPicture = null;
            this.GrdPopup.NodeOpenPicture = null;
            this.GrdPopup.OutlineCol = -1;
            this.GrdPopup.Rows = 2;
            this.GrdPopup.Size = new System.Drawing.Size(408, 241);
            this.GrdPopup.StyleInfo = resources.GetString("GrdPopup.StyleInfo");
            this.GrdPopup.TabIndex = 226;
            this.GrdPopup.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "GRN Wise",
            "Invoice WIse",
            "Jobcard No Wise"});
            this.CmbType.Location = new System.Drawing.Point(704, 8);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(206, 23);
            this.CmbType.TabIndex = 226;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged_1);
            // 
            // lblrpttype
            // 
            this.lblrpttype.AutoSize = true;
            this.lblrpttype.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.lblrpttype.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrpttype.Location = new System.Drawing.Point(623, 12);
            this.lblrpttype.Name = "lblrpttype";
            this.lblrpttype.Size = new System.Drawing.Size(79, 15);
            this.lblrpttype.TabIndex = 227;
            this.lblrpttype.Text = "Report Type :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(2, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(78, 15);
            this.label1.TabIndex = 446;
            this.label1.Text = "JobCard No :";
            // 
            // TxtJobCard
            // 
            this.TxtJobCard.AcceptsReturn = true;
            this.TxtJobCard.BackColor = System.Drawing.SystemColors.Window;
            this.TxtJobCard.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCard.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtJobCard.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCard.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtJobCard.Location = new System.Drawing.Point(82, 37);
            this.TxtJobCard.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtJobCard.MaxLength = 100;
            this.TxtJobCard.Name = "TxtJobCard";
            this.TxtJobCard.ReadOnly = true;
            this.TxtJobCard.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtJobCard.Size = new System.Drawing.Size(176, 21);
            this.TxtJobCard.TabIndex = 445;
            this.TxtJobCard.Tag = "S Location Name";
            this.TxtJobCard.DoubleClick += new System.EventHandler(this.TxtJobCard_DoubleClick);
            this.TxtJobCard.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCard_KeyDown);
            this.TxtJobCard.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCard_KeyPress);
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdSummary.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.GrdSummary.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdSummary.Location = new System.Drawing.Point(5, 108);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.NewRowWatermark = "Click to add new row";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.ScrollOptions = ((C1.Win.C1FlexGrid.ScrollFlags)((C1.Win.C1FlexGrid.ScrollFlags.DelayedScroll | C1.Win.C1FlexGrid.ScrollFlags.ShowScrollTips)));
            this.GrdSummary.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdSummary.ShowCellLabels = true;
            this.GrdSummary.ShowCursor = true;
            this.GrdSummary.Size = new System.Drawing.Size(1232, 232);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 464;
            this.GrdSummary.TabStop = false;
            this.GrdSummary.Tree.LineColor = System.Drawing.Color.Black;
            // 
            // CmbVendorType
            // 
            this.CmbVendorType.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbVendorType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbVendorType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbVendorType.FormattingEnabled = true;
            this.CmbVendorType.Items.AddRange(new object[] {
            "Supplier",
            "Customer"});
            this.CmbVendorType.Location = new System.Drawing.Point(378, 37);
            this.CmbVendorType.Name = "CmbVendorType";
            this.CmbVendorType.Size = new System.Drawing.Size(140, 23);
            this.CmbVendorType.TabIndex = 465;
            this.CmbVendorType.Tag = "";
            // 
            // LbVendorType
            // 
            this.LbVendorType.AutoSize = true;
            this.LbVendorType.BackColor = System.Drawing.Color.Transparent;
            this.LbVendorType.Cursor = System.Windows.Forms.Cursors.Default;
            this.LbVendorType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LbVendorType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LbVendorType.Location = new System.Drawing.Point(285, 39);
            this.LbVendorType.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LbVendorType.Name = "LbVendorType";
            this.LbVendorType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LbVendorType.Size = new System.Drawing.Size(91, 15);
            this.LbVendorType.TabIndex = 466;
            this.LbVendorType.Text = "Supplier Type  :";
            // 
            // cmbAccYear
            // 
            this.cmbAccYear.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.cmbAccYear.FormattingEnabled = true;
            this.cmbAccYear.Location = new System.Drawing.Point(378, 12);
            this.cmbAccYear.Name = "cmbAccYear";
            this.cmbAccYear.Size = new System.Drawing.Size(205, 23);
            this.cmbAccYear.TabIndex = 467;
            this.cmbAccYear.Tag = "S Account Year";
            // 
            // label2
            // 
            this.label2.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.Transparent;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(285, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(84, 15);
            this.label2.TabIndex = 468;
            this.label2.Text = "Account Year :";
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
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.dataGridViewTextBoxColumn5.DefaultCellStyle = dataGridViewCellStyle7;
            this.dataGridViewTextBoxColumn5.HeaderText = "Supplier Name";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTextBoxColumn5.Width = 200;
            // 
            // dataGridViewTextBoxColumn6
            // 
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle8.Format = "F0";
            this.dataGridViewTextBoxColumn6.DefaultCellStyle = dataGridViewCellStyle8;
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
            // comboBox1
            // 
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Items.AddRange(new object[] {
            "GRN Wise",
            "Invoice WIse",
            "Batch No Wise",
            "Jobcard No Wise"});
            this.comboBox1.Location = new System.Drawing.Point(522, 37);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(61, 23);
            this.comboBox1.TabIndex = 469;
            this.comboBox1.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(101, 413);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(70, 15);
            this.label3.TabIndex = 470;
            this.label3.Text = "Inward Qty :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(109, 436);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(62, 15);
            this.label4.TabIndex = 471;
            this.label4.Text = "Issue Qty :";
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(173, 433);
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(143, 21);
            this.textBox1.TabIndex = 472;
            // 
            // textBox2
            // 
            this.textBox2.Location = new System.Drawing.Point(173, 410);
            this.textBox2.Name = "textBox2";
            this.textBox2.Size = new System.Drawing.Size(143, 21);
            this.textBox2.TabIndex = 473;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(120, 459);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(51, 15);
            this.label5.TabIndex = 474;
            this.label5.Text = "Bal Qty :";
            // 
            // textBox3
            // 
            this.textBox3.Location = new System.Drawing.Point(173, 456);
            this.textBox3.Name = "textBox3";
            this.textBox3.Size = new System.Drawing.Size(143, 21);
            this.textBox3.TabIndex = 475;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(160, 383);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(71, 15);
            this.label7.TabIndex = 476;
            this.label7.Text = "RM Details ";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Location = new System.Drawing.Point(914, 436);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(65, 15);
            this.label9.TabIndex = 478;
            this.label9.Text = "Scarp Qty :";
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Location = new System.Drawing.Point(545, 433);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(71, 15);
            this.label10.TabIndex = 479;
            this.label10.Text = "Invoice Qty :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Location = new System.Drawing.Point(539, 410);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(77, 15);
            this.label11.TabIndex = 480;
            this.label11.Text = "Inhouse Qty :";
            // 
            // textBox4
            // 
            this.textBox4.Location = new System.Drawing.Point(981, 433);
            this.textBox4.Name = "textBox4";
            this.textBox4.Size = new System.Drawing.Size(143, 21);
            this.textBox4.TabIndex = 481;
            // 
            // textBox5
            // 
            this.textBox5.Location = new System.Drawing.Point(618, 430);
            this.textBox5.Name = "textBox5";
            this.textBox5.Size = new System.Drawing.Size(143, 21);
            this.textBox5.TabIndex = 482;
            // 
            // textBox6
            // 
            this.textBox6.Location = new System.Drawing.Point(618, 407);
            this.textBox6.Name = "textBox6";
            this.textBox6.Size = new System.Drawing.Size(143, 21);
            this.textBox6.TabIndex = 483;
            this.textBox6.TextChanged += new System.EventHandler(this.textBox6_TextChanged);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(606, 383);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(70, 15);
            this.label8.TabIndex = 484;
            this.label8.Text = "WIP Details";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(565, 456);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(51, 15);
            this.label12.TabIndex = 485;
            this.label12.Text = "Bal Qty :";
            // 
            // textBox7
            // 
            this.textBox7.Location = new System.Drawing.Point(618, 453);
            this.textBox7.Name = "textBox7";
            this.textBox7.Size = new System.Drawing.Size(143, 21);
            this.textBox7.TabIndex = 486;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Location = new System.Drawing.Point(978, 383);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(80, 15);
            this.label13.TabIndex = 487;
            this.label13.Text = "Scarp Details";
            // 
            // FrmJobcardVSGRNStatusNEW
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1241, 544);
            this.Controls.Add(this.label13);
            this.Controls.Add(this.textBox7);
            this.Controls.Add(this.label12);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.textBox6);
            this.Controls.Add(this.textBox5);
            this.Controls.Add(this.textBox4);
            this.Controls.Add(this.label11);
            this.Controls.Add(this.label10);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.textBox3);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.textBox2);
            this.Controls.Add(this.textBox1);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.comboBox1);
            this.Controls.Add(this.cmbAccYear);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.CmbVendorType);
            this.Controls.Add(this.LbVendorType);
            this.Controls.Add(this.GrdSummary);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtJobCard);
            this.Controls.Add(this.lblrpttype);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.LblHp6);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.LblHp4);
            this.Controls.Add(this.LblLocCode);
            this.Controls.Add(this.txtInvoiceNo);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.LblHp2);
            this.Controls.Add(this.Lblhp1);
            this.Controls.Add(this.c);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtSuppName);
            this.Controls.Add(this.LblSupplierCode);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.txtPartCode);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.GrdPOFlx);
            this.Controls.Add(this.PnlPopup);
            this.Controls.Add(this.TxtItemName);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmJobcardVSGRNStatusNEW";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Traceability ";
            this.Activated += new System.EventHandler(this.FrmJobInitiationNote_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJobInitiationNote_FormClosing);
            this.Load += new System.EventHandler(this.FrmJobInitiationNote_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).EndInit();
            this.PnlPopup.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPopup)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label LblSupplierCode;
        private System.Windows.Forms.TextBox TxtSuppName;
        public System.Windows.Forms.TextBox txtPartCode;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label c;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp2;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn7;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn8;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox txtInvoiceNo;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Label LblHp6;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPOFlx;
        private System.Windows.Forms.Panel PnlPopup;
        private System.Windows.Forms.Button BtnClose;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPopup;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label lblrpttype;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtJobCard;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        private System.Windows.Forms.ComboBox CmbVendorType;
        public System.Windows.Forms.Label LbVendorType;
        private System.Windows.Forms.ComboBox cmbAccYear;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox comboBox1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox textBox3;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox textBox4;
        private System.Windows.Forms.TextBox textBox5;
        private System.Windows.Forms.TextBox textBox6;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.TextBox textBox7;
        private System.Windows.Forms.Label label13;
    }
}