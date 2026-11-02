namespace SWOT_MFG
{
    partial class FrmReturableDCSummaryReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmReturableDCSummaryReport));
            this.label1 = new System.Windows.Forms.Label();
            this.LblHp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label24 = new System.Windows.Forms.Label();
            this.CmbGrnType = new System.Windows.Forms.ComboBox();
            this.lblGrnType = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdSummaryReport = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.TxtDcNo = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummaryReport)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(460, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(13, 14);
            this.label1.TabIndex = 172;
            this.label1.Text = "*";
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(471, 18);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(100, 14);
            this.LblHp.TabIndex = 171;
            this.LblHp.Text = "Press F1 For Help";
            this.LblHp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(223, 12);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(236, 22);
            this.TxtLocationName.TabIndex = 169;
            this.TxtLocationName.Tag = "";
            this.TxtLocationName.TextChanged += new System.EventHandler(this.TxtLocationName_TextChanged);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(134, 12);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(90, 22);
            this.TxtLocationCode.TabIndex = 168;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(46, 15);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(88, 14);
            this.label24.TabIndex = 170;
            this.label24.Text = "Location Code :";
            // 
            // CmbGrnType
            // 
            this.CmbGrnType.BackColor = System.Drawing.Color.White;
            this.CmbGrnType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbGrnType.FormattingEnabled = true;
            this.CmbGrnType.Items.AddRange(new object[] {
            "All",
            "Returnable",
            "Non Returnable"});
            this.CmbGrnType.Location = new System.Drawing.Point(722, 11);
            this.CmbGrnType.Name = "CmbGrnType";
            this.CmbGrnType.Size = new System.Drawing.Size(100, 21);
            this.CmbGrnType.TabIndex = 186;
            this.CmbGrnType.SelectedIndexChanged += new System.EventHandler(this.CmbGrnType_SelectedIndexChanged);
            // 
            // lblGrnType
            // 
            this.lblGrnType.AutoSize = true;
            this.lblGrnType.Location = new System.Drawing.Point(657, 15);
            this.lblGrnType.Name = "lblGrnType";
            this.lblGrnType.Size = new System.Drawing.Size(64, 13);
            this.lblGrnType.TabIndex = 185;
            this.lblGrnType.Text = "GRN Type :";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(40, 40);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(94, 14);
            this.LblCustCode.TabIndex = 188;
            this.LblCustCode.Text = "Customer Code :";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BackColor = System.Drawing.Color.White;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(134, 36);
            this.TxtCustCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtCustCode.MaxLength = 100;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(90, 22);
            this.TxtCustCode.TabIndex = 189;
            this.TxtCustCode.TabStop = false;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(223, 36);
            this.TxtCustName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCustName.MinimumSize = new System.Drawing.Size(150, 22);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.Size = new System.Drawing.Size(236, 22);
            this.TxtCustName.TabIndex = 190;
            this.TxtCustName.Tag = "";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(461, 40);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(13, 14);
            this.label2.TabIndex = 192;
            this.label2.Text = "*";
            this.label2.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(472, 41);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(100, 14);
            this.label3.TabIndex = 191;
            this.label3.Text = "Press F1 For Help";
            this.label3.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(63, 64);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(68, 14);
            this.label4.TabIndex = 193;
            this.label4.Text = "Item Code :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(134, 60);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtItemCode.MaxLength = 100;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(90, 22);
            this.TxtItemCode.TabIndex = 194;
            this.TxtItemCode.TabStop = false;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.Color.LightGray;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Enabled = false;
            this.TxtItemName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(223, 60);
            this.TxtItemName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtItemName.MinimumSize = new System.Drawing.Size(150, 22);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(236, 22);
            this.TxtItemName.TabIndex = 195;
            this.TxtItemName.Tag = "";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(811, 65);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(15, 18);
            this.label5.TabIndex = 461;
            this.label5.Text = "*";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(953, 65);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(15, 18);
            this.label6.TabIndex = 460;
            this.label6.Text = "*";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(935, 64);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 459;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(790, 64);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 458;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(861, 64);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 457;
            this.TxtTo.Tag = "";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(723, 64);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 456;
            this.TxtFrom.Tag = "";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(833, 67);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 455;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(678, 67);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 454;
            this.LblFrom.Text = "From :";
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(970, 8);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 465;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(1008, 8);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 464;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(927, 8);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 463;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(830, 8);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 28);
            this.BtnProcess.TabIndex = 462;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdSummaryReport
            // 
            this.GrdSummaryReport.AllowEditing = false;
            this.GrdSummaryReport.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.GrdSummaryReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdSummaryReport.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdSummaryReport.AutoResize = true;
            this.GrdSummaryReport.BackColor = System.Drawing.Color.White;
            this.GrdSummaryReport.ColumnInfo = resources.GetString("GrdSummaryReport.ColumnInfo");
            this.GrdSummaryReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSummaryReport.ForeColor = System.Drawing.Color.Black;
            this.GrdSummaryReport.Location = new System.Drawing.Point(3, 93);
            this.GrdSummaryReport.Name = "GrdSummaryReport";
            this.GrdSummaryReport.Rows.Count = 2;
            this.GrdSummaryReport.Rows.DefaultSize = 20;
            this.GrdSummaryReport.Rows.Fixed = 2;
            this.GrdSummaryReport.Size = new System.Drawing.Size(1077, 376);
            this.GrdSummaryReport.StyleInfo = resources.GetString("GrdSummaryReport.StyleInfo");
            this.GrdSummaryReport.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummaryReport.TabIndex = 6696;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(460, 62);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(13, 14);
            this.label7.TabIndex = 6698;
            this.label7.Text = "*";
            this.label7.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Location = new System.Drawing.Point(471, 62);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(100, 14);
            this.label8.TabIndex = 6697;
            this.label8.Text = "Press F1 For Help";
            this.label8.Visible = false;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label9.Location = new System.Drawing.Point(678, 43);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(44, 14);
            this.label9.TabIndex = 6699;
            this.label9.Text = "Dc No :";
            // 
            // TxtPartName
            // 
            this.TxtPartName.AcceptsReturn = true;
            this.TxtPartName.BackColor = System.Drawing.Color.LightGray;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Enabled = false;
            this.TxtPartName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartName.Location = new System.Drawing.Point(806, 39);
            this.TxtPartName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtPartName.MinimumSize = new System.Drawing.Size(150, 22);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.Size = new System.Drawing.Size(236, 22);
            this.TxtPartName.TabIndex = 6701;
            this.TxtPartName.Tag = "";
            this.TxtPartName.Visible = false;
            // 
            // TxtDcNo
            // 
            this.TxtDcNo.BackColor = System.Drawing.Color.White;
            this.TxtDcNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDcNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtDcNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDcNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtDcNo.Location = new System.Drawing.Point(723, 39);
            this.TxtDcNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtDcNo.MaxLength = 100;
            this.TxtDcNo.Name = "TxtDcNo";
            this.TxtDcNo.ReadOnly = true;
            this.TxtDcNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtDcNo.Size = new System.Drawing.Size(245, 22);
            this.TxtDcNo.TabIndex = 6700;
            this.TxtDcNo.TabStop = false;
            this.TxtDcNo.Tag = "";
            this.TxtDcNo.HelpRequested += new System.Windows.Forms.HelpEventHandler(this.TxtPart_HelpRequested);
            this.TxtDcNo.DoubleClick += new System.EventHandler(this.TxtPart_DoubleClick);
            this.TxtDcNo.Enter += new System.EventHandler(this.TxtPart_Enter);
            this.TxtDcNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPart_KeyDown);
            this.TxtDcNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPart_KeyPress);
            this.TxtDcNo.Leave += new System.EventHandler(this.TxtPart_Leave);
            // 
            // FrmReturableDCSummaryReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1082, 476);
            this.Controls.Add(this.TxtDcNo);
            this.Controls.Add(this.TxtPartName);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.GrdSummaryReport);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.DTP6);
            this.Controls.Add(this.DTP5);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtCustName);
            this.Controls.Add(this.TxtCustCode);
            this.Controls.Add(this.LblCustCode);
            this.Controls.Add(this.CmbGrnType);
            this.Controls.Add(this.lblGrnType);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.LblHp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.label24);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmReturableDCSummaryReport";
            this.Text = "Returable / Non Returable DC";
            this.Load += new System.EventHandler(this.GRNSummaryReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummaryReport)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHp;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label label24;
        private System.Windows.Forms.ComboBox CmbGrnType;
        private System.Windows.Forms.Label lblGrnType;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtCustCode;
        public System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        public System.Windows.Forms.Label label4;
        public System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummaryReport;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.TextBox TxtPartName;
        public System.Windows.Forms.TextBox TxtDcNo;

    }
}