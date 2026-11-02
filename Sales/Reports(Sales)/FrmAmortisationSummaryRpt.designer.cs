namespace SWOT_MFG
{
    partial class FrmAmortisationSummaryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmAmortisationSummaryRpt));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrdGrnSumm = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.TxtPONo = new System.Windows.Forms.TextBox();
            this.LblPoNo = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtSuppCode = new System.Windows.Forms.TextBox();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.LblHelpSub = new System.Windows.Forms.Label();
            this.TxtWorkorderNo = new System.Windows.Forms.TextBox();
            this.LblWoNo = new System.Windows.Forms.Label();
            this.TxtWorkorderDate = new System.Windows.Forms.TextBox();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.LblHp4 = new System.Windows.Forms.Label();
            this.LblLocCode = new System.Windows.Forms.Label();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.LblSupplierCode = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.CmbInvType = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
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
            this.GrpReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrpReport.Location = new System.Drawing.Point(0, 102);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1288, 431);
            this.GrpReport.TabIndex = 3;
            this.GrpReport.TabStop = false;
            // 
            // GrdGrnSumm
            // 
            this.GrdGrnSumm.BackColor = System.Drawing.Color.White;
            this.GrdGrnSumm.BackColorAlternate = System.Drawing.Color.White;
            this.GrdGrnSumm.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdGrnSumm.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdGrnSumm.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdGrnSumm.Cols = 19;
            this.GrdGrnSumm.ColumnInfo = "19,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdGrnSumm.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdGrnSumm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdGrnSumm.ForeColor = System.Drawing.Color.Black;
            this.GrdGrnSumm.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdGrnSumm.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdGrnSumm.GridColor = System.Drawing.Color.Wheat;
            this.GrdGrnSumm.GridColorFixed = System.Drawing.Color.Black;
            this.GrdGrnSumm.Location = new System.Drawing.Point(11, 7);
            this.GrdGrnSumm.Name = "GrdGrnSumm";
            this.GrdGrnSumm.NodeClosedPicture = null;
            this.GrdGrnSumm.NodeOpenPicture = null;
            this.GrdGrnSumm.OutlineCol = -1;
            this.GrdGrnSumm.Size = new System.Drawing.Size(1274, 417);
            this.GrdGrnSumm.StyleInfo = resources.GetString("GrdGrnSumm.StyleInfo");
            this.GrdGrnSumm.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdGrnSumm.TabIndex = 437;
            this.GrdGrnSumm.TreeColor = System.Drawing.Color.DarkGray;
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
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.CmbInvType);
            this.GrpOptions.Controls.Add(this.label2);
            this.GrpOptions.Controls.Add(this.LblHelpSub);
            this.GrpOptions.Controls.Add(this.TxtWorkorderNo);
            this.GrpOptions.Controls.Add(this.LblWoNo);
            this.GrpOptions.Controls.Add(this.TxtWorkorderDate);
            this.GrpOptions.Controls.Add(this.LblSDate);
            this.GrpOptions.Controls.Add(this.DTP6);
            this.GrpOptions.Controls.Add(this.TxtTo);
            this.GrpOptions.Controls.Add(this.LblTo);
            this.GrpOptions.Controls.Add(this.DTP5);
            this.GrpOptions.Controls.Add(this.TxtFrom);
            this.GrpOptions.Controls.Add(this.LblFrom);
            this.GrpOptions.Controls.Add(this.LblHp6);
            this.GrpOptions.Controls.Add(this.TxtLocName);
            this.GrpOptions.Controls.Add(this.LblHp4);
            this.GrpOptions.Controls.Add(this.LblLocCode);
            this.GrpOptions.Controls.Add(this.TxtLocCode);
            this.GrpOptions.Controls.Add(this.Lblhp1);
            this.GrpOptions.Controls.Add(this.TxtCustName);
            this.GrpOptions.Controls.Add(this.TxtItemName);
            this.GrpOptions.Controls.Add(this.LblSupplierCode);
            this.GrpOptions.Controls.Add(this.label6);
            this.GrpOptions.Controls.Add(this.TxtItemCode);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.TxtCustCode);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1288, 102);
            this.GrpOptions.TabIndex = 2;
            this.GrpOptions.TabStop = false;
            // 
            // LblHelpSub
            // 
            this.LblHelpSub.AutoSize = true;
            this.LblHelpSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHelpSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelpSub.ForeColor = System.Drawing.Color.Blue;
            this.LblHelpSub.Location = new System.Drawing.Point(300, 73);
            this.LblHelpSub.Name = "LblHelpSub";
            this.LblHelpSub.Size = new System.Drawing.Size(105, 15);
            this.LblHelpSub.TabIndex = 436;
            this.LblHelpSub.Text = "Press F1 For Help";
            this.LblHelpSub.Visible = false;
            // 
            // TxtWorkorderNo
            // 
            this.TxtWorkorderNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkorderNo.Location = new System.Drawing.Point(106, 71);
            this.TxtWorkorderNo.Name = "TxtWorkorderNo";
            this.TxtWorkorderNo.Size = new System.Drawing.Size(193, 21);
            this.TxtWorkorderNo.TabIndex = 438;
            this.TxtWorkorderNo.DoubleClick += new System.EventHandler(this.TxtWorkorderNo_DoubleClick);
            this.TxtWorkorderNo.Enter += new System.EventHandler(this.TxtWorkorderNo_Enter);
            this.TxtWorkorderNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWorkorderNo_KeyDown);
            this.TxtWorkorderNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWorkorderNo_KeyPress);
            this.TxtWorkorderNo.Leave += new System.EventHandler(this.TxtWorkorderNo_Leave);
            // 
            // LblWoNo
            // 
            this.LblWoNo.AutoSize = true;
            this.LblWoNo.Location = new System.Drawing.Point(9, 74);
            this.LblWoNo.Name = "LblWoNo";
            this.LblWoNo.Size = new System.Drawing.Size(94, 15);
            this.LblWoNo.TabIndex = 437;
            this.LblWoNo.Text = "Work Order No :";
            // 
            // TxtWorkorderDate
            // 
            this.TxtWorkorderDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkorderDate.Location = new System.Drawing.Point(106, 71);
            this.TxtWorkorderDate.Name = "TxtWorkorderDate";
            this.TxtWorkorderDate.Size = new System.Drawing.Size(193, 21);
            this.TxtWorkorderDate.TabIndex = 439;
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(610, 16);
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
            this.DTP6.Location = new System.Drawing.Point(791, 15);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 261;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged_1);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(725, 15);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 260;
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(696, 17);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 259;
            this.LblTo.Text = "To :";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(588, 14);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 258;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged_1);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(517, 14);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 257;
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(471, 16);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 256;
            this.LblFrom.Text = "From :";
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(734, 44);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 253;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.White;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(185, 45);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(114, 21);
            this.TxtLocName.TabIndex = 245;
            this.TxtLocName.Tag = "S Item Code";
            // 
            // LblHp4
            // 
            this.LblHp4.AutoSize = true;
            this.LblHp4.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp4.ForeColor = System.Drawing.Color.Blue;
            this.LblHp4.Location = new System.Drawing.Point(300, 47);
            this.LblHp4.Name = "LblHp4";
            this.LblHp4.Size = new System.Drawing.Size(105, 15);
            this.LblHp4.TabIndex = 242;
            this.LblHp4.Text = "Press F1 For Help";
            this.LblHp4.Visible = false;
            // 
            // LblLocCode
            // 
            this.LblLocCode.AutoSize = true;
            this.LblLocCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblLocCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocCode.ForeColor = System.Drawing.Color.Black;
            this.LblLocCode.Location = new System.Drawing.Point(10, 47);
            this.LblLocCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocCode.Name = "LblLocCode";
            this.LblLocCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocCode.Size = new System.Drawing.Size(92, 15);
            this.LblLocCode.TabIndex = 241;
            this.LblLocCode.Text = "Location Code :";
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocCode.Location = new System.Drawing.Point(105, 45);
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
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(737, 72);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 234;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.White;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.Location = new System.Drawing.Point(516, 41);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(215, 21);
            this.TxtCustName.TabIndex = 227;
            this.TxtCustName.Tag = "S Customer Name";
            this.TxtCustName.DoubleClick += new System.EventHandler(this.TxtCustName_DoubleClick);
            this.TxtCustName.Enter += new System.EventHandler(this.TxtCustName_Enter);
            this.TxtCustName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustName_KeyDown);
            this.TxtCustName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustName_KeyPress);
            this.TxtCustName.Leave += new System.EventHandler(this.TxtCustName_Leave);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(516, 69);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(215, 21);
            this.TxtItemName.TabIndex = 226;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // LblSupplierCode
            // 
            this.LblSupplierCode.AutoSize = true;
            this.LblSupplierCode.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSupplierCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSupplierCode.Location = new System.Drawing.Point(411, 44);
            this.LblSupplierCode.Name = "LblSupplierCode";
            this.LblSupplierCode.Size = new System.Drawing.Size(103, 15);
            this.LblSupplierCode.TabIndex = 230;
            this.LblSupplierCode.Text = "Customer Name :";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(439, 72);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(74, 15);
            this.label6.TabIndex = 229;
            this.label6.Text = "Item Name :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(520, 69);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(167, 21);
            this.TxtItemCode.TabIndex = 238;
            this.TxtItemCode.Tag = "S Item Code";
            this.TxtItemCode.Visible = false;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1082, 10);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(90, 26);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click_1);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1085, 43);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 26);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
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
            // TxtCustCode
            // 
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Location = new System.Drawing.Point(615, 41);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(116, 21);
            this.TxtCustCode.TabIndex = 435;
            // 
            // CmbInvType
            // 
            this.CmbInvType.FormattingEnabled = true;
            this.CmbInvType.Items.AddRange(new object[] {
            "Detailed",
            "Summary"});
            this.CmbInvType.Location = new System.Drawing.Point(106, 10);
            this.CmbInvType.Name = "CmbInvType";
            this.CmbInvType.Size = new System.Drawing.Size(143, 23);
            this.CmbInvType.TabIndex = 441;
            this.CmbInvType.SelectedIndexChanged += new System.EventHandler(this.CmbInvType_SelectedIndexChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(23, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(79, 15);
            this.label2.TabIndex = 440;
            this.label2.Text = "Report Type :";
            // 
            // FrmAmortisationSummaryRpt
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
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmAmortisationSummaryRpt";
            this.Text = "Amortisation Summary Report";
            this.Activated += new System.EventHandler(this.FrmAmortisationSummaryRpt_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAmortisationSummaryRpt_FormClosing_1);
            this.Load += new System.EventHandler(this.FrmAmortisationSummaryRpt_Load);
            this.GrpReport.ResumeLayout(false);
            this.GrpReport.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).EndInit();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private System.Windows.Forms.TextBox TxtAccountYear;
        public System.Windows.Forms.TextBox TxtPONo;
        public System.Windows.Forms.Label LblPoNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSuppCode;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHp6;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label LblHp4;
        public System.Windows.Forms.Label LblLocCode;
        public System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label LblSupplierCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label LblHelpSub;
        private System.Windows.Forms.TextBox TxtWorkorderNo;
        private System.Windows.Forms.Label LblWoNo;
        private System.Windows.Forms.TextBox TxtWorkorderDate;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdGrnSumm;
        private System.Windows.Forms.ComboBox CmbInvType;
        private System.Windows.Forms.Label label2;
    }
}