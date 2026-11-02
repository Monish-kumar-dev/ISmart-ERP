namespace SWOT_MFG
{
    partial class FrmClosingStock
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmClosingStock));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblSino = new System.Windows.Forms.Label();
            this.LblLocationCode = new System.Windows.Forms.Label();
            this.LblAccountCode = new System.Windows.Forms.Label();
            this.LblClosingDate = new System.Windows.Forms.Label();
            this.LblClosingValue = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblLocationName = new System.Windows.Forms.Label();
            this.LblAccountName = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtSINo = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtAccountCode = new System.Windows.Forms.TextBox();
            this.TxtClosingStockDate = new System.Windows.Forms.TextBox();
            this.TxtClosingStockValue = new System.Windows.Forms.TextBox();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtAccountName = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtLocationSearch = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.GrdLocation = new System.Windows.Forms.DataGridView();
            this.SINO = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Date = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LocationCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LocationName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Edit1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.Delete = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLocation)).BeginInit();
            this.SuspendLayout();
            // 
            // LblSino
            // 
            this.LblSino.AutoSize = true;
            this.LblSino.Location = new System.Drawing.Point(69, 26);
            this.LblSino.Name = "LblSino";
            this.LblSino.Size = new System.Drawing.Size(59, 15);
            this.LblSino.TabIndex = 0;
            this.LblSino.Text = "Entry No :";
            // 
            // LblLocationCode
            // 
            this.LblLocationCode.AutoSize = true;
            this.LblLocationCode.Location = new System.Drawing.Point(36, 51);
            this.LblLocationCode.Name = "LblLocationCode";
            this.LblLocationCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocationCode.TabIndex = 1;
            this.LblLocationCode.Text = "Location Code :";
            // 
            // LblAccountCode
            // 
            this.LblAccountCode.AutoSize = true;
            this.LblAccountCode.Location = new System.Drawing.Point(40, 77);
            this.LblAccountCode.Name = "LblAccountCode";
            this.LblAccountCode.Size = new System.Drawing.Size(88, 15);
            this.LblAccountCode.TabIndex = 3;
            this.LblAccountCode.Text = "Account Code :";
            // 
            // LblClosingDate
            // 
            this.LblClosingDate.AutoSize = true;
            this.LblClosingDate.Location = new System.Drawing.Point(12, 104);
            this.LblClosingDate.Name = "LblClosingDate";
            this.LblClosingDate.Size = new System.Drawing.Size(116, 15);
            this.LblClosingDate.TabIndex = 2;
            this.LblClosingDate.Text = "Closing Stock Date :";
            // 
            // LblClosingValue
            // 
            this.LblClosingValue.AutoSize = true;
            this.LblClosingValue.Location = new System.Drawing.Point(7, 130);
            this.LblClosingValue.Name = "LblClosingValue";
            this.LblClosingValue.Size = new System.Drawing.Size(121, 15);
            this.LblClosingValue.TabIndex = 7;
            this.LblClosingValue.Text = "Closing Stock Value :";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Location = new System.Drawing.Point(457, 27);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 6;
            this.LblDate.Text = "Date :";
            // 
            // LblLocationName
            // 
            this.LblLocationName.AutoSize = true;
            this.LblLocationName.Location = new System.Drawing.Point(399, 51);
            this.LblLocationName.Name = "LblLocationName";
            this.LblLocationName.Size = new System.Drawing.Size(97, 15);
            this.LblLocationName.TabIndex = 5;
            this.LblLocationName.Text = "Location Name :";
            // 
            // LblAccountName
            // 
            this.LblAccountName.AutoSize = true;
            this.LblAccountName.Location = new System.Drawing.Point(403, 77);
            this.LblAccountName.Name = "LblAccountName";
            this.LblAccountName.Size = new System.Drawing.Size(93, 15);
            this.LblAccountName.TabIndex = 4;
            this.LblAccountName.Text = "Account Name :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(258, 287);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 33);
            this.BtnSubmit.TabIndex = 8;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(337, 287);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 33);
            this.BtnCancel.TabIndex = 9;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtSINo
            // 
            this.TxtSINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSINo.Location = new System.Drawing.Point(134, 25);
            this.TxtSINo.Name = "TxtSINo";
            this.TxtSINo.Size = new System.Drawing.Size(71, 21);
            this.TxtSINo.TabIndex = 10;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(134, 51);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(142, 21);
            this.TxtLocationCode.TabIndex = 11;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // TxtAccountCode
            // 
            this.TxtAccountCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountCode.Location = new System.Drawing.Point(134, 77);
            this.TxtAccountCode.Name = "TxtAccountCode";
            this.TxtAccountCode.Size = new System.Drawing.Size(142, 21);
            this.TxtAccountCode.TabIndex = 12;
            this.TxtAccountCode.DoubleClick += new System.EventHandler(this.TxtAccountCode_DoubleClick);
            this.TxtAccountCode.Enter += new System.EventHandler(this.TxtAccountCode_Enter);
            this.TxtAccountCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccountCode_KeyDown);
            this.TxtAccountCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccountCode_KeyPress);
            this.TxtAccountCode.Leave += new System.EventHandler(this.TxtAccountCode_Leave);
            // 
            // TxtClosingStockDate
            // 
            this.TxtClosingStockDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtClosingStockDate.Location = new System.Drawing.Point(134, 103);
            this.TxtClosingStockDate.Name = "TxtClosingStockDate";
            this.TxtClosingStockDate.Size = new System.Drawing.Size(125, 21);
            this.TxtClosingStockDate.TabIndex = 13;
            // 
            // TxtClosingStockValue
            // 
            this.TxtClosingStockValue.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtClosingStockValue.Location = new System.Drawing.Point(134, 129);
            this.TxtClosingStockValue.Name = "TxtClosingStockValue";
            this.TxtClosingStockValue.Size = new System.Drawing.Size(142, 21);
            this.TxtClosingStockValue.TabIndex = 14;
            this.TxtClosingStockValue.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtClosingStockValue_KeyPress);
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Location = new System.Drawing.Point(503, 25);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(100, 21);
            this.TxtDate.TabIndex = 15;
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(503, 50);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(208, 21);
            this.TxtLocationName.TabIndex = 16;
            // 
            // TxtAccountName
            // 
            this.TxtAccountName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountName.Location = new System.Drawing.Point(503, 77);
            this.TxtAccountName.Name = "TxtAccountName";
            this.TxtAccountName.Size = new System.Drawing.Size(208, 21);
            this.TxtAccountName.TabIndex = 17;
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(256, 103);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 19;
            this.DTP2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Controls.Add(this.Edit);
            this.tabControl1.Location = new System.Drawing.Point(0, 4);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(739, 371);
            this.tabControl1.TabIndex = 20;
            this.tabControl1.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblHelp2);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.TxtAccountCode);
            this.Add.Controls.Add(this.DTP2);
            this.Add.Controls.Add(this.LblSino);
            this.Add.Controls.Add(this.TxtAccountName);
            this.Add.Controls.Add(this.LblLocationCode);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.LblClosingDate);
            this.Add.Controls.Add(this.TxtDate);
            this.Add.Controls.Add(this.LblAccountCode);
            this.Add.Controls.Add(this.TxtClosingStockValue);
            this.Add.Controls.Add(this.LblAccountName);
            this.Add.Controls.Add(this.TxtClosingStockDate);
            this.Add.Controls.Add(this.LblLocationName);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.LblClosingValue);
            this.Add.Controls.Add(this.TxtSINo);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(731, 343);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(298, 78);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(105, 15);
            this.LblHelp2.TabIndex = 29;
            this.LblHelp2.Text = "Press F1 For Help";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(296, 53);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 28;
            this.LblHelp1.Text = "Press F1 For Help";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(602, 314);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 27;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(281, 27);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 26;
            this.label4.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(281, 82);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 25;
            this.label3.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(281, 54);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 24;
            this.LblS1.Text = "*";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Location = new System.Drawing.Point(205, 25);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(70, 21);
            this.TxtAccYear.TabIndex = 20;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.TxtLocationSearch);
            this.Edit.Controls.Add(this.label5);
            this.Edit.Controls.Add(this.GrdLocation);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(731, 343);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(304, 16);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(105, 15);
            this.LblSHelp.TabIndex = 19;
            this.LblSHelp.Text = "Press F1 For Help";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(477, 14);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(81, 31);
            this.BtnShowAll.TabIndex = 18;
            this.BtnShowAll.Text = "Sho&w All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtLocationSearch
            // 
            this.TxtLocationSearch.Location = new System.Drawing.Point(198, 14);
            this.TxtLocationSearch.Name = "TxtLocationSearch";
            this.TxtLocationSearch.Size = new System.Drawing.Size(100, 21);
            this.TxtLocationSearch.TabIndex = 17;
            this.TxtLocationSearch.TextChanged += new System.EventHandler(this.TxtLocationSearch_TextChanged);
            this.TxtLocationSearch.DoubleClick += new System.EventHandler(this.TxtLocationSearch_DoubleClick);
            this.TxtLocationSearch.Enter += new System.EventHandler(this.TxtLocationSearch_Enter);
            this.TxtLocationSearch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationSearch_KeyDown);
            this.TxtLocationSearch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationSearch_KeyPress);
            this.TxtLocationSearch.Leave += new System.EventHandler(this.TxtLocationSearch_Leave);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(103, 15);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(92, 15);
            this.label5.TabIndex = 16;
            this.label5.Text = "Location Code :";
            // 
            // GrdLocation
            // 
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdLocation.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle1;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdLocation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdLocation.ColumnHeadersHeight = 50;
            this.GrdLocation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLocation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.SINO,
            this.Date,
            this.LocationCode,
            this.LocationName,
            this.AccountCode,
            this.AccountName,
            this.Edit1,
            this.Delete});
            this.GrdLocation.Location = new System.Drawing.Point(6, 51);
            this.GrdLocation.Name = "GrdLocation";
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdLocation.RowHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdLocation.RowHeadersWidth = 55;
            this.GrdLocation.Size = new System.Drawing.Size(725, 252);
            this.GrdLocation.TabIndex = 0;
            this.GrdLocation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLocation_CellContentClick);
            // 
            // SINO
            // 
            this.SINO.HeaderText = "Entry No";
            this.SINO.Name = "SINO";
            // 
            // Date
            // 
            this.Date.HeaderText = "Date";
            this.Date.Name = "Date";
            // 
            // LocationCode
            // 
            this.LocationCode.HeaderText = "Location Code";
            this.LocationCode.Name = "LocationCode";
            // 
            // LocationName
            // 
            this.LocationName.HeaderText = "Location Name";
            this.LocationName.Name = "LocationName";
            // 
            // AccountCode
            // 
            this.AccountCode.HeaderText = "Account Code";
            this.AccountCode.Name = "AccountCode";
            // 
            // AccountName
            // 
            this.AccountName.HeaderText = "Account Name";
            this.AccountName.Name = "AccountName";
            // 
            // Edit1
            // 
            this.Edit1.HeaderText = "Edit1";
            this.Edit1.Name = "Edit1";
            // 
            // Delete
            // 
            this.Delete.HeaderText = "";
            this.Delete.Name = "Delete";
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Location Code";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.Width = 61;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Location Name";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.Width = 58;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Location Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.Width = 111;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Location Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.Width = 116;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "Account Code";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.Width = 107;
            // 
            // dataGridViewTextBoxColumn6
            // 
            this.dataGridViewTextBoxColumn6.HeaderText = "Account Name";
            this.dataGridViewTextBoxColumn6.Name = "dataGridViewTextBoxColumn6";
            this.dataGridViewTextBoxColumn6.Width = 112;
            // 
            // FrmClosingStock
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(744, 375);
            this.Controls.Add(this.tabControl1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmClosingStock";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Closing Stock";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmClosingStock_FormClosing);
            this.Load += new System.EventHandler(this.FrmMaster_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmClosingStock_KeyPress);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLocation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblSino;
        private System.Windows.Forms.Label LblLocationCode;
        private System.Windows.Forms.Label LblAccountCode;
        private System.Windows.Forms.Label LblClosingDate;
        private System.Windows.Forms.Label LblClosingValue;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblLocationName;
        private System.Windows.Forms.Label LblAccountName;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtSINo;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtAccountCode;
        private System.Windows.Forms.TextBox TxtClosingStockDate;
        private System.Windows.Forms.TextBox TxtClosingStockValue;
        private System.Windows.Forms.TextBox TxtDate;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtAccountName;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.DataGridView GrdLocation;
        private System.Windows.Forms.TextBox TxtLocationSearch;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label LblSHelp;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn6;
        private System.Windows.Forms.DataGridViewTextBoxColumn SINO;
        private System.Windows.Forms.DataGridViewTextBoxColumn Date;
        private System.Windows.Forms.DataGridViewTextBoxColumn LocationCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn LocationName;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountName;
        private System.Windows.Forms.DataGridViewImageColumn Edit1;
        private System.Windows.Forms.DataGridViewImageColumn Delete;
    }
}