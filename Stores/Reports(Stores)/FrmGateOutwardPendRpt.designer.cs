namespace SWOT_MFG
{
    partial class FrmGateOutwardPendRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGateOutwardPendRpt));
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TxtVendorName = new System.Windows.Forms.TextBox();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtInwardno = new System.Windows.Forms.TextBox();
            this.LblVendorCode = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.LblGateInwardNo = new System.Windows.Forms.Label();
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.FlexGRNInward = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.GrpOptions.SuspendLayout();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGRNInward)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.CmbType);
            this.GrpOptions.Controls.Add(this.TxtVendorName);
            this.GrpOptions.Controls.Add(this.TxtVendorCode);
            this.GrpOptions.Controls.Add(this.button1);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.LblHelp2);
            this.GrpOptions.Controls.Add(this.LblHelp);
            this.GrpOptions.Controls.Add(this.TxtLocationName);
            this.GrpOptions.Controls.Add(this.TxtLocationCode);
            this.GrpOptions.Controls.Add(this.label7);
            this.GrpOptions.Controls.Add(this.LblHelp1);
            this.GrpOptions.Controls.Add(this.LblSDate);
            this.GrpOptions.Controls.Add(this.DTP2);
            this.GrpOptions.Controls.Add(this.DTP1);
            this.GrpOptions.Controls.Add(this.TxtTo);
            this.GrpOptions.Controls.Add(this.TxtFrom);
            this.GrpOptions.Controls.Add(this.LblTo);
            this.GrpOptions.Controls.Add(this.LblFrom);
            this.GrpOptions.Controls.Add(this.TxtInwardno);
            this.GrpOptions.Controls.Add(this.LblVendorCode);
            this.GrpOptions.Controls.Add(this.TxtItemName);
            this.GrpOptions.Controls.Add(this.TxtItemCode);
            this.GrpOptions.Controls.Add(this.LblGateInwardNo);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1168, 89);
            this.GrpOptions.TabIndex = 1;
            this.GrpOptions.TabStop = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Invoice",
            "Returnable DC",
            "Subcontractor DC"});
            this.CmbType.Location = new System.Drawing.Point(133, 43);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(133, 21);
            this.CmbType.TabIndex = 258;
            // 
            // TxtVendorName
            // 
            this.TxtVendorName.BackColor = System.Drawing.Color.White;
            this.TxtVendorName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorName.Location = new System.Drawing.Point(679, 44);
            this.TxtVendorName.Name = "TxtVendorName";
            this.TxtVendorName.ReadOnly = true;
            this.TxtVendorName.Size = new System.Drawing.Size(167, 21);
            this.TxtVendorName.TabIndex = 257;
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.BackColor = System.Drawing.Color.White;
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorCode.Location = new System.Drawing.Point(557, 44);
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.ReadOnly = true;
            this.TxtVendorCode.Size = new System.Drawing.Size(122, 21);
            this.TxtVendorCode.TabIndex = 256;
            this.TxtVendorCode.Tag = "";
            this.TxtVendorCode.DoubleClick += new System.EventHandler(this.TxtVendorCode_DoubleClick);
            this.TxtVendorCode.Enter += new System.EventHandler(this.TxtVendorCode_Enter);
            this.TxtVendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVendorCode_KeyDown);
            this.TxtVendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVendorCode_KeyPress);
            this.TxtVendorCode.Leave += new System.EventHandler(this.TxtVendorCode_Leave);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1063, 50);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(80, 25);
            this.button1.TabIndex = 255;
            this.button1.Text = "&Refresh";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(959, 50);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 25);
            this.BtnProcess.TabIndex = 254;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Location = new System.Drawing.Point(959, 20);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(100, 25);
            this.BtnExcelExport.TabIndex = 253;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._btnPrint.Location = new System.Drawing.Point(1063, 20);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 252;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.BackColor = System.Drawing.SystemColors.Control;
            this.LblHelp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(852, 45);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(105, 15);
            this.LblHelp2.TabIndex = 251;
            this.LblHelp2.Text = "Press F1 For Help";
            this.LblHelp2.Visible = false;
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(361, 17);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 248;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(212, 15);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(146, 21);
            this.TxtLocationName.TabIndex = 245;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(133, 15);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 244;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(39, 18);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(92, 15);
            this.label7.TabIndex = 246;
            this.label7.Text = "Location Code :";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.BackColor = System.Drawing.SystemColors.Control;
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(362, 45);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(105, 15);
            this.LblHelp1.TabIndex = 217;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(611, 16);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 216;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(801, 15);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 215;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(589, 15);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 214;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(732, 15);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 213;
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(518, 15);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 212;
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(703, 17);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 211;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(472, 17);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 210;
            this.LblFrom.Text = "From :";
            // 
            // TxtInwardno
            // 
            this.TxtInwardno.AcceptsReturn = true;
            this.TxtInwardno.BackColor = System.Drawing.SystemColors.Window;
            this.TxtInwardno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInwardno.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtInwardno.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInwardno.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtInwardno.Location = new System.Drawing.Point(133, 43);
            this.TxtInwardno.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtInwardno.MaxLength = 100;
            this.TxtInwardno.Name = "TxtInwardno";
            this.TxtInwardno.ReadOnly = true;
            this.TxtInwardno.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtInwardno.Size = new System.Drawing.Size(10, 21);
            this.TxtInwardno.TabIndex = 0;
            this.TxtInwardno.Tag = "S Material Request No";
            this.TxtInwardno.Visible = false;
            this.TxtInwardno.DoubleClick += new System.EventHandler(this.TxtInwardno_DoubleClick);
            this.TxtInwardno.Enter += new System.EventHandler(this.TxtInwardno_Enter);
            this.TxtInwardno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInwardno_KeyDown);
            this.TxtInwardno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInwardno_KeyPress);
            this.TxtInwardno.Leave += new System.EventHandler(this.TxtInwardno_Leave);
            // 
            // LblVendorCode
            // 
            this.LblVendorCode.AutoSize = true;
            this.LblVendorCode.BackColor = System.Drawing.SystemColors.Control;
            this.LblVendorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVendorCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblVendorCode.Location = new System.Drawing.Point(472, 46);
            this.LblVendorCode.Name = "LblVendorCode";
            this.LblVendorCode.Size = new System.Drawing.Size(84, 15);
            this.LblVendorCode.TabIndex = 174;
            this.LblVendorCode.Text = "Vendor Code :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(133, 43);
            this.TxtItemName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtItemName.MaxLength = 100;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(51, 21);
            this.TxtItemName.TabIndex = 249;
            this.TxtItemName.Tag = "";
            this.TxtItemName.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(240, 43);
            this.TxtItemCode.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtItemCode.MaxLength = 100;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(10, 21);
            this.TxtItemCode.TabIndex = 250;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.Visible = false;
            // 
            // LblGateInwardNo
            // 
            this.LblGateInwardNo.AutoSize = true;
            this.LblGateInwardNo.BackColor = System.Drawing.SystemColors.Control;
            this.LblGateInwardNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGateInwardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGateInwardNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblGateInwardNo.Location = new System.Drawing.Point(89, 45);
            this.LblGateInwardNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGateInwardNo.Name = "LblGateInwardNo";
            this.LblGateInwardNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGateInwardNo.Size = new System.Drawing.Size(39, 15);
            this.LblGateInwardNo.TabIndex = 177;
            this.LblGateInwardNo.Text = "Type :";
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.FlexGRNInward);
            this.GrpReport.Location = new System.Drawing.Point(0, 89);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1166, 374);
            this.GrpReport.TabIndex = 2;
            this.GrpReport.TabStop = false;
            // 
            // FlexGRNInward
            // 
            this.FlexGRNInward.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlexGRNInward.BackColor = System.Drawing.Color.White;
            this.FlexGRNInward.BackColorAlternate = System.Drawing.Color.White;
            this.FlexGRNInward.BackColorBkg = System.Drawing.Color.Ivory;
            this.FlexGRNInward.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.FlexGRNInward.BackColorSel = System.Drawing.Color.Wheat;
            this.FlexGRNInward.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexGRNInward.Cols = 14;
            this.FlexGRNInward.ColumnInfo = resources.GetString("FlexGRNInward.ColumnInfo");
            this.FlexGRNInward.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexGRNInward.FixedCols = 0;
            this.FlexGRNInward.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlexGRNInward.ForeColor = System.Drawing.Color.Black;
            this.FlexGRNInward.ForeColorFixed = System.Drawing.Color.Black;
            this.FlexGRNInward.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.FlexGRNInward.GridColor = System.Drawing.Color.Wheat;
            this.FlexGRNInward.GridColorFixed = System.Drawing.Color.Black;
            this.FlexGRNInward.Location = new System.Drawing.Point(4, 17);
            this.FlexGRNInward.Name = "FlexGRNInward";
            this.FlexGRNInward.NodeClosedPicture = null;
            this.FlexGRNInward.NodeOpenPicture = null;
            this.FlexGRNInward.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlexGRNInward.OutlineCol = 0;
            this.FlexGRNInward.Rows = 1;
            this.FlexGRNInward.Size = new System.Drawing.Size(1158, 353);
            this.FlexGRNInward.StyleInfo = resources.GetString("FlexGRNInward.StyleInfo");
            this.FlexGRNInward.TabIndex = 0;
            this.FlexGRNInward.Tree.Column = 0;
            this.FlexGRNInward.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlexGRNInward.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmGateOutwardPendRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1168, 467);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmGateOutwardPendRpt";
            this.Tag = "GateOutward Pending";
            this.Text = "Gate Outward Pending";
            this.Activated += new System.EventHandler(this.FrmGRNGateInwardPendRpt_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmGRNGateInwardPendRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmGRNGateInwardPendRpt_Load);
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.GrpReport.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGRNInward)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        public System.Windows.Forms.TextBox TxtInwardno;
        private System.Windows.Forms.Label LblVendorCode;
        public System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        public System.Windows.Forms.Label LblGateInwardNo;
        private System.Windows.Forms.GroupBox GrpReport;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexGRNInward;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.TextBox TxtVendorName;
        private System.Windows.Forms.TextBox TxtVendorCode;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.ComboBox CmbType;
    }
}