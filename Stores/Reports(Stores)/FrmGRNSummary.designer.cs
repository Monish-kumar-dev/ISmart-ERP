namespace SWOT_MFG
{
    partial class FrmGRNSummary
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGRNSummary));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrdGrnSumm = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.TxtPONo = new System.Windows.Forms.TextBox();
            this.LblPoNo = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSuppCode = new System.Windows.Forms.TextBox();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.LblHp3 = new System.Windows.Forms.Label();
            this._btnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.LblMain = new System.Windows.Forms.Label();
            this.TxtMain = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.LblGRNNo = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.LblSupplierCode = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtSuppName = new System.Windows.Forms.TextBox();
            this.LblHlp = new System.Windows.Forms.Label();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.LblHp5 = new System.Windows.Forms.Label();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.lblhelpmaterial = new System.Windows.Forms.Label();
            this.txtMaterial = new System.Windows.Forms.TextBox();
            this.lblMaterial = new System.Windows.Forms.Label();
            this.LblHelpSub = new System.Windows.Forms.Label();
            this.TxtSubgroupName = new System.Windows.Forms.TextBox();
            this.LblSubgroupname = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtMainName = new System.Windows.Forms.TextBox();
            this.TxtSubgroupcode = new System.Windows.Forms.TextBox();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).BeginInit();
            this.GrpOptions.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrdGrnSumm);
            this.GrpReport.Controls.Add(this.TxtAccountYear);
            this.GrpReport.Controls.Add(this.TxtPONo);
            this.GrpReport.Controls.Add(this.LblPoNo);
            this.GrpReport.Controls.Add(this.label1);
            this.GrpReport.Controls.Add(this.TxtSuppCode);
            this.GrpReport.Controls.Add(this.TxtSubName);
            this.GrpReport.Controls.Add(this.LblSub);
            this.GrpReport.Controls.Add(this.TxtSub);
            this.GrpReport.Controls.Add(this.LblHp3);
            this.GrpReport.Location = new System.Drawing.Point(0, 102);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1288, 431);
            this.GrpReport.TabIndex = 1;
            this.GrpReport.TabStop = false;
            // 
            // GrdGrnSumm
            // 
            this.GrdGrnSumm.AllowAddNew = true;
            this.GrdGrnSumm.AllowEditing = false;
            this.GrdGrnSumm.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.GrdGrnSumm.BackColor = System.Drawing.Color.White;
            this.GrdGrnSumm.ColumnInfo = resources.GetString("GrdGrnSumm.ColumnInfo");
            this.GrdGrnSumm.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdGrnSumm.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdGrnSumm.ForeColor = System.Drawing.Color.Black;
            this.GrdGrnSumm.Location = new System.Drawing.Point(4, 18);
            this.GrdGrnSumm.Name = "GrdGrnSumm";
            this.GrdGrnSumm.Rows.Count = 2;
            this.GrdGrnSumm.Rows.DefaultSize = 20;
            this.GrdGrnSumm.Size = new System.Drawing.Size(1280, 409);
            this.GrdGrnSumm.StyleInfo = resources.GetString("GrdGrnSumm.StyleInfo");
            this.GrdGrnSumm.TabIndex = 212;
            this.GrdGrnSumm.Tree.Column = 4;
            this.GrdGrnSumm.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(990, 68);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(86, 21);
            this.TxtAccountYear.TabIndex = 429;
            this.TxtAccountYear.Tag = "";
            this.TxtAccountYear.Visible = false;
            // 
            // TxtPONo
            // 
            this.TxtPONo.BackColor = System.Drawing.Color.White;
            this.TxtPONo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPONo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPONo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPONo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPONo.Location = new System.Drawing.Point(542, 68);
            this.TxtPONo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPONo.MaxLength = 100;
            this.TxtPONo.Name = "TxtPONo";
            this.TxtPONo.ReadOnly = true;
            this.TxtPONo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPONo.Size = new System.Drawing.Size(52, 21);
            this.TxtPONo.TabIndex = 256;
            this.TxtPONo.TabStop = false;
            this.TxtPONo.Tag = "S Location Code";
            this.TxtPONo.Visible = false;
            // 
            // LblPoNo
            // 
            this.LblPoNo.AutoSize = true;
            this.LblPoNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblPoNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblPoNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPoNo.ForeColor = System.Drawing.Color.Black;
            this.LblPoNo.Location = new System.Drawing.Point(420, 68);
            this.LblPoNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPoNo.Name = "LblPoNo";
            this.LblPoNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblPoNo.Size = new System.Drawing.Size(118, 15);
            this.LblPoNo.TabIndex = 257;
            this.LblPoNo.Text = "Purchase Order No :";
            this.LblPoNo.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(460, 107);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(105, 15);
            this.label1.TabIndex = 258;
            this.label1.Text = "Press F1 For Help";
            this.label1.Visible = false;
            // 
            // TxtSuppCode
            // 
            this.TxtSuppCode.BackColor = System.Drawing.Color.White;
            this.TxtSuppCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppCode.Location = new System.Drawing.Point(725, 105);
            this.TxtSuppCode.Name = "TxtSuppCode";
            this.TxtSuppCode.ReadOnly = true;
            this.TxtSuppCode.Size = new System.Drawing.Size(184, 21);
            this.TxtSuppCode.TabIndex = 239;
            this.TxtSuppCode.Tag = "";
            this.TxtSuppCode.Visible = false;
            // 
            // TxtSubName
            // 
            this.TxtSubName.BackColor = System.Drawing.Color.White;
            this.TxtSubName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubName.Location = new System.Drawing.Point(725, 105);
            this.TxtSubName.Name = "TxtSubName";
            this.TxtSubName.ReadOnly = true;
            this.TxtSubName.Size = new System.Drawing.Size(184, 21);
            this.TxtSubName.TabIndex = 255;
            this.TxtSubName.Tag = "S Part Name";
            this.TxtSubName.Visible = false;
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.Location = new System.Drawing.Point(647, 107);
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
            this.TxtSub.Location = new System.Drawing.Point(725, 105);
            this.TxtSub.Name = "TxtSub";
            this.TxtSub.ReadOnly = true;
            this.TxtSub.Size = new System.Drawing.Size(184, 21);
            this.TxtSub.TabIndex = 251;
            this.TxtSub.Tag = "S Item Code";
            this.TxtSub.Visible = false;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(916, 108);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 236;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._btnPrint.Location = new System.Drawing.Point(1181, 43);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(98, 26);
            this._btnPrint.TabIndex = 128;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Location = new System.Drawing.Point(1181, 12);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(96, 26);
            this.BtnExcelExport.TabIndex = 129;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1085, 43);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 26);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1082, 10);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(90, 26);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblMain
            // 
            this.LblMain.AutoSize = true;
            this.LblMain.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMain.Location = new System.Drawing.Point(23, 45);
            this.LblMain.Name = "LblMain";
            this.LblMain.Size = new System.Drawing.Size(78, 15);
            this.LblMain.TabIndex = 249;
            this.LblMain.Text = "Main Group :";
            this.LblMain.Visible = false;
            // 
            // TxtMain
            // 
            this.TxtMain.BackColor = System.Drawing.Color.White;
            this.TxtMain.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMain.Location = new System.Drawing.Point(104, 43);
            this.TxtMain.Name = "TxtMain";
            this.TxtMain.ReadOnly = true;
            this.TxtMain.Size = new System.Drawing.Size(135, 21);
            this.TxtMain.TabIndex = 248;
            this.TxtMain.Tag = "S Item Code";
            this.TxtMain.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(108, 70);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(167, 21);
            this.TxtItemCode.TabIndex = 238;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BackColor = System.Drawing.Color.White;
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtGrnNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGrnNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtGrnNo.Location = new System.Drawing.Point(104, 43);
            this.TxtGrnNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtGrnNo.MaxLength = 100;
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.ReadOnly = true;
            this.TxtGrnNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtGrnNo.Size = new System.Drawing.Size(194, 21);
            this.TxtGrnNo.TabIndex = 224;
            this.TxtGrnNo.TabStop = false;
            this.TxtGrnNo.Tag = "S Location Code";
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.Enter += new System.EventHandler(this.TxtGrnNo_Enter);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            this.TxtGrnNo.Leave += new System.EventHandler(this.TxtGrnNo_Leave);
            // 
            // LblGRNNo
            // 
            this.LblGRNNo.AutoSize = true;
            this.LblGRNNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblGRNNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGRNNo.ForeColor = System.Drawing.Color.Black;
            this.LblGRNNo.Location = new System.Drawing.Point(41, 45);
            this.LblGRNNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGRNNo.Name = "LblGRNNo";
            this.LblGRNNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGRNNo.Size = new System.Drawing.Size(59, 15);
            this.LblGRNNo.TabIndex = 231;
            this.LblGRNNo.Text = "GRN No :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(27, 73);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 229;
            this.label6.Text = "Item Name :";
            // 
            // LblSupplierCode
            // 
            this.LblSupplierCode.AutoSize = true;
            this.LblSupplierCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSupplierCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSupplierCode.Location = new System.Drawing.Point(409, 44);
            this.LblSupplierCode.Name = "LblSupplierCode";
            this.LblSupplierCode.Size = new System.Drawing.Size(96, 15);
            this.LblSupplierCode.TabIndex = 230;
            this.LblSupplierCode.Text = "Supplier Name :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(104, 70);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(195, 21);
            this.TxtItemName.TabIndex = 226;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // TxtSuppName
            // 
            this.TxtSuppName.BackColor = System.Drawing.Color.White;
            this.TxtSuppName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppName.Location = new System.Drawing.Point(508, 41);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.ReadOnly = true;
            this.TxtSuppName.Size = new System.Drawing.Size(186, 21);
            this.TxtSuppName.TabIndex = 227;
            this.TxtSuppName.Tag = "S Part Name";
            this.TxtSuppName.DoubleClick += new System.EventHandler(this.TxtSuppName_DoubleClick);
            this.TxtSuppName.Enter += new System.EventHandler(this.TxtSuppName_Enter);
            this.TxtSuppName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSuppName_KeyDown);
            this.TxtSuppName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSuppName_KeyPress);
            this.TxtSuppName.Leave += new System.EventHandler(this.TxtSuppName_Leave);
            // 
            // LblHlp
            // 
            this.LblHlp.AutoSize = true;
            this.LblHlp.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHlp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHlp.ForeColor = System.Drawing.Color.Blue;
            this.LblHlp.Location = new System.Drawing.Point(301, 47);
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
            this.Lblhp1.Location = new System.Drawing.Point(301, 73);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 234;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(104, 15);
            this.TxtLocCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocCode.MaxLength = 100;
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocCode.TabIndex = 240;
            this.TxtLocCode.TabStop = false;
            this.TxtLocCode.Tag = "S Location Code";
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
            this.LblHp4.Location = new System.Drawing.Point(302, 17);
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
            this.TxtLocName.Location = new System.Drawing.Point(184, 15);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(114, 21);
            this.TxtLocName.TabIndex = 245;
            this.TxtLocName.Tag = "S Item Code";
            // 
            // LblHp5
            // 
            this.LblHp5.AutoSize = true;
            this.LblHp5.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp5.ForeColor = System.Drawing.Color.Blue;
            this.LblHp5.Location = new System.Drawing.Point(301, 46);
            this.LblHp5.Name = "LblHp5";
            this.LblHp5.Size = new System.Drawing.Size(105, 15);
            this.LblHp5.TabIndex = 250;
            this.LblHp5.Text = "Press F1 For Help";
            this.LblHp5.Visible = false;
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(699, 47);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 253;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.lblhelpmaterial);
            this.GrpOptions.Controls.Add(this.txtMaterial);
            this.GrpOptions.Controls.Add(this.lblMaterial);
            this.GrpOptions.Controls.Add(this.LblHelpSub);
            this.GrpOptions.Controls.Add(this.TxtSubgroupName);
            this.GrpOptions.Controls.Add(this.LblSubgroupname);
            this.GrpOptions.Controls.Add(this.label2);
            this.GrpOptions.Controls.Add(this.CmbType);
            this.GrpOptions.Controls.Add(this.LblSDate);
            this.GrpOptions.Controls.Add(this.DTP6);
            this.GrpOptions.Controls.Add(this.TxtTo);
            this.GrpOptions.Controls.Add(this.LblTo);
            this.GrpOptions.Controls.Add(this.DTP5);
            this.GrpOptions.Controls.Add(this.TxtFrom);
            this.GrpOptions.Controls.Add(this.LblFrom);
            this.GrpOptions.Controls.Add(this.LblHp5);
            this.GrpOptions.Controls.Add(this.LblHlp);
            this.GrpOptions.Controls.Add(this.LblGRNNo);
            this.GrpOptions.Controls.Add(this.TxtGrnNo);
            this.GrpOptions.Controls.Add(this.TxtMain);
            this.GrpOptions.Controls.Add(this.LblMain);
            this.GrpOptions.Controls.Add(this.LblHp6);
            this.GrpOptions.Controls.Add(this.TxtLocName);
            this.GrpOptions.Controls.Add(this.LblHp4);
            this.GrpOptions.Controls.Add(this.LblLocCode);
            this.GrpOptions.Controls.Add(this.TxtLocCode);
            this.GrpOptions.Controls.Add(this.Lblhp1);
            this.GrpOptions.Controls.Add(this.TxtSuppName);
            this.GrpOptions.Controls.Add(this.TxtItemName);
            this.GrpOptions.Controls.Add(this.LblSupplierCode);
            this.GrpOptions.Controls.Add(this.label6);
            this.GrpOptions.Controls.Add(this.TxtItemCode);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.TxtMainName);
            this.GrpOptions.Controls.Add(this.TxtSubgroupcode);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1288, 113);
            this.GrpOptions.TabIndex = 0;
            this.GrpOptions.TabStop = false;
            this.GrpOptions.Enter += new System.EventHandler(this.GrpOptions_Enter);
            // 
            // lblhelpmaterial
            // 
            this.lblhelpmaterial.AutoSize = true;
            this.lblhelpmaterial.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelpmaterial.ForeColor = System.Drawing.Color.Blue;
            this.lblhelpmaterial.Location = new System.Drawing.Point(1085, 75);
            this.lblhelpmaterial.Name = "lblhelpmaterial";
            this.lblhelpmaterial.Size = new System.Drawing.Size(55, 15);
            this.lblhelpmaterial.TabIndex = 447;
            this.lblhelpmaterial.Text = "Press F1";
            // 
            // txtMaterial
            // 
            this.txtMaterial.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMaterial.Location = new System.Drawing.Point(907, 72);
            this.txtMaterial.Name = "txtMaterial";
            this.txtMaterial.Size = new System.Drawing.Size(168, 21);
            this.txtMaterial.TabIndex = 446;
            this.txtMaterial.DoubleClick += new System.EventHandler(this.txtMaterial_DoubleClick);
            this.txtMaterial.Enter += new System.EventHandler(this.txtMaterial_Enter);
            this.txtMaterial.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMaterial_KeyDown);
            this.txtMaterial.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMaterial_KeyPress);
            this.txtMaterial.Leave += new System.EventHandler(this.txtMaterial_Leave);
            // 
            // lblMaterial
            // 
            this.lblMaterial.AutoSize = true;
            this.lblMaterial.Location = new System.Drawing.Point(813, 75);
            this.lblMaterial.Name = "lblMaterial";
            this.lblMaterial.Size = new System.Drawing.Size(87, 15);
            this.lblMaterial.TabIndex = 445;
            this.lblMaterial.Text = "Material Type :";
            // 
            // LblHelpSub
            // 
            this.LblHelpSub.AutoSize = true;
            this.LblHelpSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHelpSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelpSub.ForeColor = System.Drawing.Color.Blue;
            this.LblHelpSub.Location = new System.Drawing.Point(702, 74);
            this.LblHelpSub.Name = "LblHelpSub";
            this.LblHelpSub.Size = new System.Drawing.Size(105, 15);
            this.LblHelpSub.TabIndex = 430;
            this.LblHelpSub.Text = "Press F1 For Help";
            this.LblHelpSub.Visible = false;
            // 
            // TxtSubgroupName
            // 
            this.TxtSubgroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubgroupName.Location = new System.Drawing.Point(507, 72);
            this.TxtSubgroupName.Name = "TxtSubgroupName";
            this.TxtSubgroupName.Size = new System.Drawing.Size(185, 21);
            this.TxtSubgroupName.TabIndex = 433;
            this.TxtSubgroupName.DoubleClick += new System.EventHandler(this.TxtSubgroupName_DoubleClick);
            this.TxtSubgroupName.Enter += new System.EventHandler(this.TxtSubgroupName_Enter);
            this.TxtSubgroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubgroupName_KeyDown);
            this.TxtSubgroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubgroupName_KeyPress);
            this.TxtSubgroupName.Leave += new System.EventHandler(this.TxtSubgroupName_Leave);
            // 
            // LblSubgroupname
            // 
            this.LblSubgroupname.AutoSize = true;
            this.LblSubgroupname.Location = new System.Drawing.Point(440, 75);
            this.LblSubgroupname.Name = "LblSubgroupname";
            this.LblSubgroupname.Size = new System.Drawing.Size(61, 15);
            this.LblSubgroupname.TabIndex = 432;
            this.LblSubgroupname.Text = "Category :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Cursor = System.Windows.Forms.Cursors.Default;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Black;
            this.label2.Location = new System.Drawing.Point(467, 15);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label2.Size = new System.Drawing.Size(36, 15);
            this.label2.TabIndex = 431;
            this.label2.Text = "Type:";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "General",
            "RM Purchase",
            "Detailed Report"});
            this.CmbType.Location = new System.Drawing.Point(509, 11);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(141, 23);
            this.CmbType.TabIndex = 430;
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(821, 17);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 262;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(1012, 15);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 261;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            this.DTP6.Validated += new System.EventHandler(this.DTP6_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(927, 15);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 260;
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(898, 17);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 259;
            this.LblTo.Text = "To :";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(799, 15);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 258;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(714, 15);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 257;
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(668, 17);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 256;
            this.LblFrom.Text = "From :";
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(9, 17);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 241;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtMainName
            // 
            this.TxtMainName.BackColor = System.Drawing.Color.White;
            this.TxtMainName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtMainName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtMainName.Location = new System.Drawing.Point(104, 43);
            this.TxtMainName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtMainName.MaxLength = 100;
            this.TxtMainName.Name = "TxtMainName";
            this.TxtMainName.ReadOnly = true;
            this.TxtMainName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtMainName.Size = new System.Drawing.Size(135, 21);
            this.TxtMainName.TabIndex = 254;
            this.TxtMainName.TabStop = false;
            this.TxtMainName.Tag = "S Location Code";
            this.TxtMainName.Visible = false;
            // 
            // TxtSubgroupcode
            // 
            this.TxtSubgroupcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubgroupcode.Location = new System.Drawing.Point(508, 72);
            this.TxtSubgroupcode.Name = "TxtSubgroupcode";
            this.TxtSubgroupcode.Size = new System.Drawing.Size(100, 21);
            this.TxtSubgroupcode.TabIndex = 434;
            // 
            // FrmGRNSummary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1288, 533);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGRNSummary";
            this.Text = "Supplier Grn ";
            this.Activated += new System.EventHandler(this.FrmMatReqVsIssue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatReqVsIssue_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatReqVsIssue_Load);
            this.GrpReport.ResumeLayout(false);
            this.GrpReport.PerformLayout();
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
        private System.Windows.Forms.Label LblMain;
        private System.Windows.Forms.TextBox TxtMain;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.TextBox TxtSuppCode;
        private System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.TextBox TxtGrnNo;
        public System.Windows.Forms.Label LblGRNNo;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblSupplierCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtSuppName;
        private System.Windows.Forms.Label LblHlp;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblHp3;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label LblHp4;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label LblHp5;
        private System.Windows.Forms.Label LblHp6;
        private System.Windows.Forms.TextBox TxtSubName;
        public System.Windows.Forms.TextBox TxtPONo;
        public System.Windows.Forms.Label LblPoNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox GrpOptions;
        public System.Windows.Forms.Label LblLocCode;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblSDate;
        public System.Windows.Forms.TextBox TxtMainName;
        public System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.TextBox TxtSubgroupcode;
        private System.Windows.Forms.TextBox TxtSubgroupName;
        private System.Windows.Forms.Label LblSubgroupname;
        private System.Windows.Forms.Label LblHelpSub;
        private System.Windows.Forms.Label lblhelpmaterial;
        private System.Windows.Forms.TextBox txtMaterial;
        private System.Windows.Forms.Label lblMaterial;
    }
}