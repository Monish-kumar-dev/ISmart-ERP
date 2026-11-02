namespace SWOT_MFG
{
    partial class FrmDespatchVsInvoice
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDespatchVsInvoice));
            this.TblCtrlDespatchVsInvoice = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GridDespatchVsInvoice = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTransDate = new System.Windows.Forms.TextBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblOutwardNo = new System.Windows.Forms.Label();
            this.TxtTransNo = new System.Windows.Forms.TextBox();
            this.LblOutwardDate = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblEdit = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSTransNo = new System.Windows.Forms.TextBox();
            this.label26 = new System.Windows.Forms.Label();
            this.GrdEditDespatchVsInvoice = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TblCtrlDespatchVsInvoice.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridDespatchVsInvoice)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditDespatchVsInvoice)).BeginInit();
            this.SuspendLayout();
            // 
            // TblCtrlDespatchVsInvoice
            // 
            this.TblCtrlDespatchVsInvoice.Controls.Add(this.Add);
            this.TblCtrlDespatchVsInvoice.Controls.Add(this.Edit);
            this.TblCtrlDespatchVsInvoice.Location = new System.Drawing.Point(6, 3);
            this.TblCtrlDespatchVsInvoice.Name = "TblCtrlDespatchVsInvoice";
            this.TblCtrlDespatchVsInvoice.SelectedIndex = 0;
            this.TblCtrlDespatchVsInvoice.Size = new System.Drawing.Size(1110, 521);
            this.TblCtrlDespatchVsInvoice.TabIndex = 0;
            this.TblCtrlDespatchVsInvoice.SelectedIndexChanged += new System.EventHandler(this.TblCtrlDespatchVsInvoice_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.TxtCustomerName);
            this.Add.Controls.Add(this.TxtCustomerCode);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GridDespatchVsInvoice);
            this.Add.Controls.Add(this.BtnRefresh);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtTransDate);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblOutwardNo);
            this.Add.Controls.Add(this.TxtTransNo);
            this.Add.Controls.Add(this.LblOutwardDate);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Location = new System.Drawing.Point(4, 23);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1102, 494);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BackColor = System.Drawing.Color.White;
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Enabled = false;
            this.TxtCustomerName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerName.Location = new System.Drawing.Point(598, 15);
            this.TxtCustomerName.MaxLength = 25;
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.Size = new System.Drawing.Size(178, 20);
            this.TxtCustomerName.TabIndex = 335;
            this.TxtCustomerName.Tag = "";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BackColor = System.Drawing.Color.White;
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerCode.Location = new System.Drawing.Point(530, 15);
            this.TxtCustomerCode.MaxLength = 25;
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.Size = new System.Drawing.Size(69, 20);
            this.TxtCustomerCode.TabIndex = 334;
            this.TxtCustomerCode.Tag = "";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.Tbl_CustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.Tbl_CustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.Tbl_CustomerCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(430, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(94, 14);
            this.label1.TabIndex = 333;
            this.label1.Text = "Customer Code :";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(332, 17);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(58, 15);
            this.LblHelp1.TabIndex = 331;
            this.LblHelp1.Text = "Press F1 ";
            this.LblHelp1.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(172, 15);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(154, 22);
            this.TxtLocationName.TabIndex = 202;
            this.TxtLocationName.Tag = "";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.Black;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(457, 439);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 32);
            this.BtnSubmit.TabIndex = 200;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.Black;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(558, 439);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 32);
            this.BtnCancel.TabIndex = 201;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GridDespatchVsInvoice
            // 
            this.GridDespatchVsInvoice.ColumnInfo = resources.GetString("GridDespatchVsInvoice.ColumnInfo");
            this.GridDespatchVsInvoice.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridDespatchVsInvoice.Location = new System.Drawing.Point(6, 98);
            this.GridDespatchVsInvoice.Name = "GridDespatchVsInvoice";
            this.GridDespatchVsInvoice.Rows.Count = 2;
            this.GridDespatchVsInvoice.Rows.DefaultSize = 20;
            this.GridDespatchVsInvoice.Size = new System.Drawing.Size(1087, 322);
            this.GridDespatchVsInvoice.StyleInfo = resources.GetString("GridDespatchVsInvoice.StyleInfo");
            this.GridDespatchVsInvoice.TabIndex = 199;
            this.GridDespatchVsInvoice.DoubleClick += new System.EventHandler(this.GridDespatchVsInvoice_DoubleClick);
            this.GridDespatchVsInvoice.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridDespatchVsInvoice_KeyDown);
            this.GridDespatchVsInvoice.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GridDespatchVsInvoice_KeyPress);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.Black;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(557, 47);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 32);
            this.BtnRefresh.TabIndex = 198;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.Black;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(482, 47);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(6, 2, 6, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 32);
            this.BtnProcess.TabIndex = 197;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(216, 44);
            this.TxtAccYear.MaxLength = 25;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(110, 20);
            this.TxtAccYear.TabIndex = 196;
            this.TxtAccYear.Tag = "S Cost Category Code";
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(1017, 44);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 23);
            this.DTP1.TabIndex = 195;
            this.DTP1.Value = new System.DateTime(2011, 12, 6, 0, 0, 0, 0);
            // 
            // TxtTransDate
            // 
            this.TxtTransDate.AcceptsReturn = true;
            this.TxtTransDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtTransDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtTransDate.Enabled = false;
            this.TxtTransDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtTransDate.Location = new System.Drawing.Point(915, 45);
            this.TxtTransDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTransDate.MaximumSize = new System.Drawing.Size(110, 22);
            this.TxtTransDate.MaxLength = 100;
            this.TxtTransDate.Name = "TxtTransDate";
            this.TxtTransDate.ReadOnly = true;
            this.TxtTransDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtTransDate.Size = new System.Drawing.Size(103, 20);
            this.TxtTransDate.TabIndex = 191;
            this.TxtTransDate.Tag = "D Trans Date";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(329, 46);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 193;
            this.LblS2.Text = "*";
            // 
            // LblOutwardNo
            // 
            this.LblOutwardNo.AutoSize = true;
            this.LblOutwardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOutwardNo.Location = new System.Drawing.Point(48, 46);
            this.LblOutwardNo.Name = "LblOutwardNo";
            this.LblOutwardNo.Size = new System.Drawing.Size(63, 15);
            this.LblOutwardNo.TabIndex = 192;
            this.LblOutwardNo.Text = "Trans No :";
            // 
            // TxtTransNo
            // 
            this.TxtTransNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtTransNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTransNo.Enabled = false;
            this.TxtTransNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTransNo.Location = new System.Drawing.Point(112, 44);
            this.TxtTransNo.MaxLength = 25;
            this.TxtTransNo.Name = "TxtTransNo";
            this.TxtTransNo.Size = new System.Drawing.Size(110, 20);
            this.TxtTransNo.TabIndex = 188;
            this.TxtTransNo.Tag = "S Trans No";
            // 
            // LblOutwardDate
            // 
            this.LblOutwardDate.AutoSize = true;
            this.LblOutwardDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblOutwardDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblOutwardDate.Location = new System.Drawing.Point(840, 47);
            this.LblOutwardDate.Name = "LblOutwardDate";
            this.LblOutwardDate.Size = new System.Drawing.Size(73, 15);
            this.LblOutwardDate.TabIndex = 194;
            this.LblOutwardDate.Text = "Trans Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(49, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(58, 14);
            this.label2.TabIndex = 189;
            this.label2.Text = "Location :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(109, 15);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(64, 22);
            this.TxtLocationCode.TabIndex = 187;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.LblEdit);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.TxtSTransNo);
            this.Edit.Controls.Add(this.label26);
            this.Edit.Controls.Add(this.GrdEditDespatchVsInvoice);
            this.Edit.Location = new System.Drawing.Point(4, 23);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1102, 494);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // LblEdit
            // 
            this.LblEdit.AutoSize = true;
            this.LblEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEdit.ForeColor = System.Drawing.Color.Blue;
            this.LblEdit.Location = new System.Drawing.Point(369, 27);
            this.LblEdit.Name = "LblEdit";
            this.LblEdit.Size = new System.Drawing.Size(58, 15);
            this.LblEdit.TabIndex = 6754;
            this.LblEdit.Text = "Press F1 ";
            this.LblEdit.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(541, 15);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(87, 35);
            this.BtnShowAll.TabIndex = 6753;
            this.BtnShowAll.Text = "&Show All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSTransNo
            // 
            this.TxtSTransNo.BackColor = System.Drawing.Color.White;
            this.TxtSTransNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSTransNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSTransNo.Location = new System.Drawing.Point(158, 23);
            this.TxtSTransNo.Margin = new System.Windows.Forms.Padding(6, 5, 6, 5);
            this.TxtSTransNo.Name = "TxtSTransNo";
            this.TxtSTransNo.ReadOnly = true;
            this.TxtSTransNo.Size = new System.Drawing.Size(205, 21);
            this.TxtSTransNo.TabIndex = 6751;
            this.TxtSTransNo.Tag = "";
            this.TxtSTransNo.TextChanged += new System.EventHandler(this.TxtSTransNo_TextChanged);
            this.TxtSTransNo.DoubleClick += new System.EventHandler(this.TxtSTransNo_DoubleClick);
            this.TxtSTransNo.Enter += new System.EventHandler(this.TxtSTransNo_Enter);
            this.TxtSTransNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSTransNo_KeyDown);
            this.TxtSTransNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSTransNo_KeyPress);
            this.TxtSTransNo.Leave += new System.EventHandler(this.TxtSTransNo_Leave);
            // 
            // label26
            // 
            this.label26.AutoSize = true;
            this.label26.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label26.ForeColor = System.Drawing.Color.Black;
            this.label26.Location = new System.Drawing.Point(92, 26);
            this.label26.Margin = new System.Windows.Forms.Padding(6, 0, 6, 0);
            this.label26.Name = "label26";
            this.label26.Size = new System.Drawing.Size(63, 15);
            this.label26.TabIndex = 6752;
            this.label26.Text = "Trans No :";
            // 
            // GrdEditDespatchVsInvoice
            // 
            this.GrdEditDespatchVsInvoice.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdEditDespatchVsInvoice.ColumnInfo = resources.GetString("GrdEditDespatchVsInvoice.ColumnInfo");
            this.GrdEditDespatchVsInvoice.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEditDespatchVsInvoice.Location = new System.Drawing.Point(92, 75);
            this.GrdEditDespatchVsInvoice.Name = "GrdEditDespatchVsInvoice";
            this.GrdEditDespatchVsInvoice.Rows.Count = 2;
            this.GrdEditDespatchVsInvoice.Rows.DefaultSize = 20;
            this.GrdEditDespatchVsInvoice.Size = new System.Drawing.Size(919, 398);
            this.GrdEditDespatchVsInvoice.StyleInfo = resources.GetString("GrdEditDespatchVsInvoice.StyleInfo");
            this.GrdEditDespatchVsInvoice.TabIndex = 438;
            this.GrdEditDespatchVsInvoice.TabStop = false;
            this.GrdEditDespatchVsInvoice.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.GrdEditDespatchVsInvoice_AfterSort);
            this.GrdEditDespatchVsInvoice.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdEditDespatchVsInvoice_MouseClick);
            // 
            // FrmDespatchVsInvoice
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1114, 524);
            this.Controls.Add(this.TblCtrlDespatchVsInvoice);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmDespatchVsInvoice";
            this.Text = "Despatch Failure";
            this.Load += new System.EventHandler(this.FrmDespatchVsInvoice_Load);
            this.TblCtrlDespatchVsInvoice.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridDespatchVsInvoice)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditDespatchVsInvoice)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblCtrlDespatchVsInvoice;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.DateTimePicker DTP1;
        public System.Windows.Forms.TextBox TxtTransDate;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblOutwardNo;
        private System.Windows.Forms.TextBox TxtTransNo;
        private System.Windows.Forms.Label LblOutwardDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid GridDespatchVsInvoice;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtLocationName;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdEditDespatchVsInvoice;
        private System.Windows.Forms.TextBox TxtSTransNo;
        private System.Windows.Forms.Label label26;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblEdit;
        private System.Windows.Forms.TextBox TxtCustomerName;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.Label label1;
    }
}