namespace SWOT_MFG
{
    partial class FrmJobcardVSGRNStatus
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmJobcardVSGRNStatus));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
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
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.lblrpttype = new System.Windows.Forms.Label();
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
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
            this.label6.Location = new System.Drawing.Point(7, 60);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 28;
            this.label6.Text = "Item Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(81, 60);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(206, 21);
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
            this.LblSupplierCode.Location = new System.Drawing.Point(28, 35);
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
            this.TxtSuppName.Location = new System.Drawing.Point(82, 35);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.ReadOnly = true;
            this.TxtSuppName.Size = new System.Drawing.Size(201, 21);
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
            this.txtPartCode.Location = new System.Drawing.Point(606, 61);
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
            this.c.Location = new System.Drawing.Point(536, 67);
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
            this.LblHp2.Location = new System.Drawing.Point(820, 39);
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
            this.TxtItemCode.Location = new System.Drawing.Point(288, 60);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(204, 21);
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
            this.LblLocCode.Location = new System.Drawing.Point(525, 35);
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
            this.txtInvoiceNo.Location = new System.Drawing.Point(606, 33);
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
            this.LblHp4.Location = new System.Drawing.Point(306, 86);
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
            this.LblHp6.Location = new System.Drawing.Point(291, 37);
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
            this.button2.Location = new System.Drawing.Point(935, 13);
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
            this.button1.Location = new System.Drawing.Point(1018, 13);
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
            this.BtnProcess.Location = new System.Drawing.Point(934, 45);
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
            this.GrdPOFlx.Size = new System.Drawing.Size(823, 305);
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
            this.PnlPopup.Size = new System.Drawing.Size(408, 288);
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
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "GRN Wise",
            "Invoice WIse"});
            this.CmbType.Location = new System.Drawing.Point(606, 5);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(206, 23);
            this.CmbType.TabIndex = 226;
            // 
            // lblrpttype
            // 
            this.lblrpttype.AutoSize = true;
            this.lblrpttype.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.lblrpttype.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrpttype.Location = new System.Drawing.Point(525, 9);
            this.lblrpttype.Name = "lblrpttype";
            this.lblrpttype.Size = new System.Drawing.Size(79, 15);
            this.lblrpttype.TabIndex = 227;
            this.lblrpttype.Text = "Report Type :";
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(5, 111);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.Size = new System.Drawing.Size(1190, 421);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 444;
            // 
            // FrmJobcardVSGRNStatus
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1241, 544);
            this.Controls.Add(this.GrdSummary);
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
            this.Name = "FrmJobcardVSGRNStatus";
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
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
    }
}