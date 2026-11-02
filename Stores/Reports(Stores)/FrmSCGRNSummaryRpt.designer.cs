namespace SWOT_MFG
{
    partial class FrmSCGRNSummaryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSCGRNSummaryRpt));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrdGrnSumm = new C1.Win.C1FlexGrid.C1FlexGrid();
            this._btnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.LblSub = new System.Windows.Forms.Label();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.TxtIssItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtSup = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.LblIssCode = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtIssItemName = new System.Windows.Forms.TextBox();
            this.LblHlp = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.label4 = new System.Windows.Forms.Label();
            this.CmpGrnType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtScGrnno = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblSCGrnNo = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtSubCode = new System.Windows.Forms.TextBox();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).BeginInit();
            this.GrpOptions.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrdGrnSumm);
            this.GrpReport.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.GrpReport.Location = new System.Drawing.Point(0, 93);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1288, 458);
            this.GrpReport.TabIndex = 1;
            this.GrpReport.TabStop = false;
            // 
            // GrdGrnSumm
            // 
            this.GrdGrnSumm.AllowAddNew = true;
            this.GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdGrnSumm.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdGrnSumm.ColumnInfo = resources.GetString("GrdGrnSumm.ColumnInfo");
            this.GrdGrnSumm.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdGrnSumm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdGrnSumm.Location = new System.Drawing.Point(4, 18);
            this.GrdGrnSumm.Name = "GrdGrnSumm";
            this.GrdGrnSumm.Rows.Count = 2;
            this.GrdGrnSumm.Rows.DefaultSize = 20;
            this.GrdGrnSumm.Size = new System.Drawing.Size(1280, 436);
            this.GrdGrnSumm.StyleInfo = resources.GetString("GrdGrnSumm.StyleInfo");
            this.GrdGrnSumm.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdGrnSumm.TabIndex = 212;
            this.GrdGrnSumm.Tree.Column = 4;
            this.GrdGrnSumm.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._btnPrint.Location = new System.Drawing.Point(1186, 42);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(91, 24);
            this._btnPrint.TabIndex = 128;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Location = new System.Drawing.Point(1186, 13);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(91, 25);
            this.BtnExcelExport.TabIndex = 129;
            this.BtnExcelExport.Text = "&Export";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1093, 13);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(88, 25);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1093, 42);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(88, 25);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.Location = new System.Drawing.Point(497, 44);
            this.LblSub.Name = "LblSub";
            this.LblSub.Size = new System.Drawing.Size(72, 15);
            this.LblSub.TabIndex = 252;
            this.LblSub.Text = "Sub Group :";
            this.LblSub.Visible = false;
            // 
            // TxtSub
            // 
            this.TxtSub.BackColor = System.Drawing.Color.White;
            this.TxtSub.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSub.Location = new System.Drawing.Point(535, 42);
            this.TxtSub.Name = "TxtSub";
            this.TxtSub.ReadOnly = true;
            this.TxtSub.Size = new System.Drawing.Size(184, 21);
            this.TxtSub.TabIndex = 251;
            this.TxtSub.Tag = "S Item Code";
            this.TxtSub.Visible = false;
            // 
            // TxtIssItemCode
            // 
            this.TxtIssItemCode.BackColor = System.Drawing.Color.White;
            this.TxtIssItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssItemCode.Location = new System.Drawing.Point(535, 42);
            this.TxtIssItemCode.Name = "TxtIssItemCode";
            this.TxtIssItemCode.ReadOnly = true;
            this.TxtIssItemCode.Size = new System.Drawing.Size(112, 21);
            this.TxtIssItemCode.TabIndex = 239;
            this.TxtIssItemCode.Tag = "";
            this.TxtIssItemCode.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(522, 42);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(152, 21);
            this.TxtItemCode.TabIndex = 238;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // TxtSup
            // 
            this.TxtSup.BackColor = System.Drawing.Color.White;
            this.TxtSup.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSup.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSup.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSup.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSup.Location = new System.Drawing.Point(102, 72);
            this.TxtSup.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSup.MaxLength = 100;
            this.TxtSup.Name = "TxtSup";
            this.TxtSup.ReadOnly = true;
            this.TxtSup.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSup.Size = new System.Drawing.Size(243, 21);
            this.TxtSup.TabIndex = 224;
            this.TxtSup.TabStop = false;
            this.TxtSup.Tag = "S Location Code";
            this.TxtSup.DoubleClick += new System.EventHandler(this.TxtSup_DoubleClick);
            this.TxtSup.Enter += new System.EventHandler(this.TxtSup_Enter);
            this.TxtSup.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSup_KeyDown);
            this.TxtSup.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSup_KeyPress);
            this.TxtSup.Leave += new System.EventHandler(this.TxtSup_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(448, 44);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 229;
            this.label6.Text = "Item Name :";
            // 
            // LblIssCode
            // 
            this.LblIssCode.AutoSize = true;
            this.LblIssCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblIssCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblIssCode.Location = new System.Drawing.Point(750, 42);
            this.LblIssCode.Name = "LblIssCode";
            this.LblIssCode.Size = new System.Drawing.Size(106, 15);
            this.LblIssCode.TabIndex = 230;
            this.LblIssCode.Text = "Issue Item Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(522, 42);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(197, 21);
            this.TxtItemName.TabIndex = 226;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // TxtIssItemName
            // 
            this.TxtIssItemName.BackColor = System.Drawing.Color.White;
            this.TxtIssItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIssItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIssItemName.Location = new System.Drawing.Point(858, 42);
            this.TxtIssItemName.Name = "TxtIssItemName";
            this.TxtIssItemName.ReadOnly = true;
            this.TxtIssItemName.Size = new System.Drawing.Size(229, 21);
            this.TxtIssItemName.TabIndex = 227;
            this.TxtIssItemName.Tag = "S Part Name";
            this.TxtIssItemName.DoubleClick += new System.EventHandler(this.TxtIssItemName_DoubleClick);
            this.TxtIssItemName.Enter += new System.EventHandler(this.TxtIssItemName_Enter);
            this.TxtIssItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtIssItemName_KeyDown);
            this.TxtIssItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIssItemName_KeyPress);
            this.TxtIssItemName.Leave += new System.EventHandler(this.TxtIssItemName_Leave);
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(347, 75);
            this.LblHlp.Name = "LblHlp";
            this.LblHlp.Size = new System.Drawing.Size(105, 15);
            this.LblHlp.TabIndex = 232;
            this.LblHlp.Text = "Press F1 For Help";
            this.LblHlp.Visible = false;
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(641, 26);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 234;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(984, 25);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 236;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(102, 45);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 240;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
            this.TxtLocCode.TextChanged += new System.EventHandler(this.TxtLocCode_TextChanged);
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(347, 45);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 242;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(182, 45);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(163, 21);
            this.TxtLocName.TabIndex = 245;
            this.TxtLocName.Tag = "S Item Code";
            // 
            // TxtSubName
            // 
            this.TxtSubName.BackColor = System.Drawing.Color.White;
            this.TxtSubName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubName.Location = new System.Drawing.Point(535, 42);
            this.TxtSubName.Name = "TxtSubName";
            this.TxtSubName.ReadOnly = true;
            this.TxtSubName.Size = new System.Drawing.Size(184, 21);
            this.TxtSubName.TabIndex = 255;
            this.TxtSubName.Tag = "S Part Name";
            this.TxtSubName.Visible = false;
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.label4);
            this.GrpOptions.Controls.Add(this.CmpGrnType);
            this.GrpOptions.Controls.Add(this.label3);
            this.GrpOptions.Controls.Add(this.CmbType);
            this.GrpOptions.Controls.Add(this.label1);
            this.GrpOptions.Controls.Add(this.TxtScGrnno);
            this.GrpOptions.Controls.Add(this.textBox2);
            this.GrpOptions.Controls.Add(this.label2);
            this.GrpOptions.Controls.Add(this.LblSDate);
            this.GrpOptions.Controls.Add(this.DTP6);
            this.GrpOptions.Controls.Add(this.TxtTo);
            this.GrpOptions.Controls.Add(this.LblTo);
            this.GrpOptions.Controls.Add(this.DTP5);
            this.GrpOptions.Controls.Add(this.TxtFrom);
            this.GrpOptions.Controls.Add(this.LblFrom);
            this.GrpOptions.Controls.Add(this.LblSCGrnNo);
            this.GrpOptions.Controls.Add(this.TxtSup);
            this.GrpOptions.Controls.Add(this.TxtLocName);
            this.GrpOptions.Controls.Add(this.LblHp4);
            this.GrpOptions.Controls.Add(this.LblLocCode);
            this.GrpOptions.Controls.Add(this.TxtLocCode);
            this.GrpOptions.Controls.Add(this.LblHp3);
            this.GrpOptions.Controls.Add(this.Lblhp1);
            this.GrpOptions.Controls.Add(this.TxtIssItemName);
            this.GrpOptions.Controls.Add(this.TxtItemName);
            this.GrpOptions.Controls.Add(this.LblIssCode);
            this.GrpOptions.Controls.Add(this.label6);
            this.GrpOptions.Controls.Add(this.TxtItemCode);
            this.GrpOptions.Controls.Add(this.TxtIssItemCode);
            this.GrpOptions.Controls.Add(this.TxtSub);
            this.GrpOptions.Controls.Add(this.LblSub);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.TxtSubName);
            this.GrpOptions.Controls.Add(this.TxtSubCode);
            this.GrpOptions.Controls.Add(this.LblHlp);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1288, 104);
            this.GrpOptions.TabIndex = 0;
            this.GrpOptions.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Black;
            this.label4.Location = new System.Drawing.Point(866, 73);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(59, 15);
            this.label4.TabIndex = 446;
            this.label4.Text = "Grn Type:";
            // 
            // CmpGrnType
            // 
            this.CmpGrnType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmpGrnType.FormattingEnabled = true;
            this.CmpGrnType.Items.AddRange(new object[] {
            "General",
            "Shearing",
            "Warehouse",
            "NPD",
            "Tool",
            "Discrete"});
            this.CmpGrnType.Location = new System.Drawing.Point(927, 69);
            this.CmpGrnType.Name = "CmpGrnType";
            this.CmpGrnType.Size = new System.Drawing.Size(141, 23);
            this.CmpGrnType.TabIndex = 445;
            this.CmpGrnType.SelectedIndexChanged += new System.EventHandler(this.CmpGrnType_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(61, 21);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(39, 15);
            this.label3.TabIndex = 444;
            this.label3.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "SubContractor GRN",
            "Production GRN"});
            this.CmbType.Location = new System.Drawing.Point(102, 17);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(243, 23);
            this.CmbType.TabIndex = 443;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(452, 73);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(63, 15);
            this.label1.TabIndex = 441;
            this.label1.Text = "ScGrnNo :";
            // 
            // TxtScGrnno
            // 
            this.TxtScGrnno.BackColor = System.Drawing.Color.White;
            this.TxtScGrnno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtScGrnno.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtScGrnno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtScGrnno.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtScGrnno.Location = new System.Drawing.Point(522, 71);
            this.TxtScGrnno.Margin = new System.Windows.Forms.Padding(4);
            this.TxtScGrnno.MaxLength = 100;
            this.TxtScGrnno.Name = "TxtScGrnno";
            this.TxtScGrnno.ReadOnly = true;
            this.TxtScGrnno.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtScGrnno.Size = new System.Drawing.Size(243, 21);
            this.TxtScGrnno.TabIndex = 439;
            this.TxtScGrnno.TabStop = false;
            this.TxtScGrnno.Tag = "";
            this.TxtScGrnno.DoubleClick += new System.EventHandler(this.TxtScGrnno_DoubleClick);
            this.TxtScGrnno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtScGrnno_KeyDown);
            this.TxtScGrnno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtScGrnno_KeyPress);
            // 
            // textBox2
            // 
            this.textBox2.BackColor = System.Drawing.Color.White;
            this.textBox2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox2.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.textBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox2.ForeColor = System.Drawing.SystemColors.WindowText;
            this.textBox2.Location = new System.Drawing.Point(665, 71);
            this.textBox2.Margin = new System.Windows.Forms.Padding(4);
            this.textBox2.MaxLength = 100;
            this.textBox2.Name = "textBox2";
            this.textBox2.ReadOnly = true;
            this.textBox2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.textBox2.Size = new System.Drawing.Size(81, 21);
            this.textBox2.TabIndex = 442;
            this.textBox2.TabStop = false;
            this.textBox2.Tag = "S Location Code";
            this.textBox2.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(767, 74);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(105, 15);
            this.label2.TabIndex = 440;
            this.label2.Text = "Press F1 For Help";
            this.label2.Visible = false;
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(615, 17);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 438;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(927, 15);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 437;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            this.DTP6.Validated += new System.EventHandler(this.DTP6_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(858, 15);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 436;
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(829, 17);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 435;
            this.LblTo.Text = "To :";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(593, 15);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 434;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(522, 15);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 433;
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(476, 17);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 432;
            this.LblFrom.Text = "From :";
            // 
            // LblSCGrnNo
            // 
            this.LblSCGrnNo.AutoSize = true;
            this.LblSCGrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSCGrnNo.Location = new System.Drawing.Point(8, 74);
            this.LblSCGrnNo.Name = "LblSCGrnNo";
            this.LblSCGrnNo.Size = new System.Drawing.Size(91, 15);
            this.LblSCGrnNo.TabIndex = 430;
            this.LblSCGrnNo.Text = "SubContractor :";
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(7, 47);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 241;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtSubCode
            // 
            this.TxtSubCode.BackColor = System.Drawing.Color.White;
            this.TxtSubCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSubCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSubCode.Location = new System.Drawing.Point(245, 72);
            this.TxtSubCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSubCode.MaxLength = 100;
            this.TxtSubCode.Name = "TxtSubCode";
            this.TxtSubCode.ReadOnly = true;
            this.TxtSubCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSubCode.Size = new System.Drawing.Size(81, 21);
            this.TxtSubCode.TabIndex = 431;
            this.TxtSubCode.TabStop = false;
            this.TxtSubCode.Tag = "S Location Code";
            this.TxtSubCode.Visible = false;
            // 
            // FrmSCGRNSummaryRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1288, 551);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSCGRNSummaryRpt";
            this.Tag = "Subcontractor GRN Summary";
            this.Text = "Subcontractor GRN";
            this.Activated += new System.EventHandler(this.FrmMatReqVsIssue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatReqVsIssue_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatReqVsIssue_Load);
            this.GrpReport.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).EndInit();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdGrnSumm;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.TextBox TxtIssItemCode;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.TextBox TxtSup;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblIssCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtIssItemName;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp3;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.GroupBox GrpOptions;
        public System.Windows.Forms.Label LblLocCode;
        private System.Windows.Forms.Label LblSCGrnNo;
        public System.Windows.Forms.TextBox TxtSubCode;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtScGrnno;
        public System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbType;
        public System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmpGrnType;
    }
}