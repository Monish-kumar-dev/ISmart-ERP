namespace  SWOT_MFG

{
    partial class FrmLedgerMapping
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLedgerMapping));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtlocationCode = new System.Windows.Forms.TextBox();
            this.TxtPreparedByCode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtPreparedByName = new System.Windows.Forms.TextBox();
            this.Txtlocationname = new System.Windows.Forms.TextBox();
            this.TxtCostcenterName = new System.Windows.Forms.TextBox();
            this.TxtCostcenterCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.ChkShowAll = new System.Windows.Forms.CheckBox();
            this.label7 = new System.Windows.Forms.Label();
            this.lblHelp = new System.Windows.Forms.Label();
            this.GrdTrial = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label8 = new System.Windows.Forms.Label();
            this.CmbCostCentercategory = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.TxtAccyear = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCan = new System.Windows.Forms.Button();
            this.TpLedgerControl = new System.Windows.Forms.TabControl();
            this.TpAdd = new System.Windows.Forms.TabPage();
            this.label13 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TpEdit = new System.Windows.Forms.TabPage();
            this.FlxGrdRoleMaster = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrbFilter = new System.Windows.Forms.GroupBox();
            this.TxtSLocationName = new System.Windows.Forms.TextBox();
            this.TxtsLocationCode = new System.Windows.Forms.TextBox();
            this.textBox2 = new System.Windows.Forms.TextBox();
            this.label19 = new System.Windows.Forms.Label();
            this.TxtSCostCenterName = new System.Windows.Forms.TextBox();
            this.label17 = new System.Windows.Forms.Label();
            this.TxtsCostcenteCode = new System.Windows.Forms.TextBox();
            this.label18 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.LblF11 = new System.Windows.Forms.Label();
            this.TxtSRoleCode = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.TxtsMainCateCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).BeginInit();
            this.TpLedgerControl.SuspendLayout();
            this.TpAdd.SuspendLayout();
            this.TpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRoleMaster)).BeginInit();
            this.GrbFilter.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(389, 80);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 3;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(105, 64);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(83, 44);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 379;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(83, 44);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 380;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(9, 47);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 381;
            this.label1.Text = "From Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(21, 47);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 382;
            this.label2.Text = "To Date :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(860, 474);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 383;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(80, 66);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker2.TabIndex = 384;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            this.dateTimePicker2.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.dateTimePicker2_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(115, 64);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 392;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(89, 58);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(121, 21);
            this.CmbPrint.TabIndex = 425;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(105, 62);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 426;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(15, 48);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(84, 15);
            this.label3.TabIndex = 427;
            this.label3.Text = "Account Year :";
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(105, 47);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(86, 21);
            this.TxtAccountYear.TabIndex = 428;
            this.TxtAccountYear.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(30, 49);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(60, 15);
            this.label4.TabIndex = 432;
            this.label4.Text = "Location :";
            // 
            // TxtlocationCode
            // 
            this.TxtlocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtlocationCode.Location = new System.Drawing.Point(94, 48);
            this.TxtlocationCode.Name = "TxtlocationCode";
            this.TxtlocationCode.Size = new System.Drawing.Size(72, 21);
            this.TxtlocationCode.TabIndex = 0;
            this.TxtlocationCode.Tag = "";
            this.TxtlocationCode.DoubleClick += new System.EventHandler(this.TxtlocationCode_DoubleClick);
            this.TxtlocationCode.Enter += new System.EventHandler(this.TxtlocationCode_Enter);
            this.TxtlocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtlocationCode_KeyDown);
            this.TxtlocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtlocationCode_KeyPress);
            this.TxtlocationCode.Leave += new System.EventHandler(this.TxtlocationCode_Leave);
            // 
            // TxtPreparedByCode
            // 
            this.TxtPreparedByCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedByCode.Location = new System.Drawing.Point(652, 75);
            this.TxtPreparedByCode.Name = "TxtPreparedByCode";
            this.TxtPreparedByCode.Size = new System.Drawing.Size(174, 21);
            this.TxtPreparedByCode.TabIndex = 435;
            this.TxtPreparedByCode.TextChanged += new System.EventHandler(this.TxtPreparedByCode_TextChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(565, 77);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(80, 15);
            this.label5.TabIndex = 434;
            this.label5.Text = "Prepared By :";
            // 
            // TxtPreparedByName
            // 
            this.TxtPreparedByName.BackColor = System.Drawing.Color.LightGray;
            this.TxtPreparedByName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedByName.Enabled = false;
            this.TxtPreparedByName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedByName.Location = new System.Drawing.Point(652, 75);
            this.TxtPreparedByName.Name = "TxtPreparedByName";
            this.TxtPreparedByName.Size = new System.Drawing.Size(174, 21);
            this.TxtPreparedByName.TabIndex = 436;
            // 
            // Txtlocationname
            // 
            this.Txtlocationname.BackColor = System.Drawing.Color.LightGray;
            this.Txtlocationname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtlocationname.Enabled = false;
            this.Txtlocationname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtlocationname.Location = new System.Drawing.Point(165, 48);
            this.Txtlocationname.Name = "Txtlocationname";
            this.Txtlocationname.ReadOnly = true;
            this.Txtlocationname.Size = new System.Drawing.Size(198, 21);
            this.Txtlocationname.TabIndex = 437;
            // 
            // TxtCostcenterName
            // 
            this.TxtCostcenterName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostcenterName.Location = new System.Drawing.Point(652, 49);
            this.TxtCostcenterName.Name = "TxtCostcenterName";
            this.TxtCostcenterName.Size = new System.Drawing.Size(212, 21);
            this.TxtCostcenterName.TabIndex = 2;
            this.TxtCostcenterName.Tag = "";
            this.TxtCostcenterName.DoubleClick += new System.EventHandler(this.TxtCostcenterName_DoubleClick);
            this.TxtCostcenterName.Enter += new System.EventHandler(this.TxtCostcenterName_Enter);
            this.TxtCostcenterName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostcenterName_KeyDown);
            this.TxtCostcenterName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostcenterName_KeyPress);
            this.TxtCostcenterName.Leave += new System.EventHandler(this.TxtCostcenterName_Leave);
            // 
            // TxtCostcenterCode
            // 
            this.TxtCostcenterCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostcenterCode.Location = new System.Drawing.Point(652, 49);
            this.TxtCostcenterCode.Name = "TxtCostcenterCode";
            this.TxtCostcenterCode.Size = new System.Drawing.Size(107, 21);
            this.TxtCostcenterCode.TabIndex = 439;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(569, 50);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(76, 15);
            this.label6.TabIndex = 438;
            this.label6.Text = "Cost Center :";
            // 
            // ChkShowAll
            // 
            this.ChkShowAll.AutoSize = true;
            this.ChkShowAll.Location = new System.Drawing.Point(483, 85);
            this.ChkShowAll.Name = "ChkShowAll";
            this.ChkShowAll.Size = new System.Drawing.Size(76, 19);
            this.ChkShowAll.TabIndex = 4;
            this.ChkShowAll.Text = "Show All ";
            this.ChkShowAll.UseVisualStyleBackColor = true;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(369, 51);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(105, 15);
            this.label7.TabIndex = 442;
            this.label7.Text = "Press F1 For Help";
            this.label7.Visible = false;
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(873, 53);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 443;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // GrdTrial
            // 
            this.GrdTrial.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdTrial.AllowUserResizing = C1.Win.C1FlexGrid.Classic.AllowUserResizeSettings.flexResizeNone;
            this.GrdTrial.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.GrdTrial.BackColorFixed = System.Drawing.Color.MediumTurquoise;
            this.GrdTrial.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdTrial.Cols = 5;
            this.GrdTrial.ColumnInfo = resources.GetString("GrdTrial.ColumnInfo");
            this.GrdTrial.Editable = C1.Win.C1FlexGrid.Classic.EditableSettings.flexEDKbdMouse;
            this.GrdTrial.FixedCols = 0;
            this.GrdTrial.Font = new System.Drawing.Font("Arial", 9F);
            this.GrdTrial.Location = new System.Drawing.Point(32, 111);
            this.GrdTrial.Name = "GrdTrial";
            this.GrdTrial.NodeClosedPicture = null;
            this.GrdTrial.NodeOpenPicture = null;
            this.GrdTrial.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdTrial.OutlineCol = -1;
            this.GrdTrial.Rows = 1;
            this.GrdTrial.Size = new System.Drawing.Size(938, 408);
            this.GrdTrial.StyleInfo = resources.GetString("GrdTrial.StyleInfo");
            this.GrdTrial.TabBehavior = C1.Win.C1FlexGrid.Classic.TabBehaviorSettings.flexTabCells;
            this.GrdTrial.TabIndex = 5;
            this.GrdTrial.TextStyle = C1.Win.C1FlexGrid.Classic.TextStyleSettings.flexTextInsetLight;
            this.GrdTrial.TextStyleFixed = C1.Win.C1FlexGrid.Classic.TextStyleSettings.flexTextInsetLight;
            this.GrdTrial.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdTrial.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdTrial.BeforeMouseDown += new C1.Win.C1FlexGrid.BeforeMouseDownEventHandler(this.GrdTrial_BeforeMouseDown);
            this.GrdTrial.AfterSelChange += new C1.Win.C1FlexGrid.RangeEventHandler(this.GrdTrial_AfterSelChange);
            this.GrdTrial.BeforeEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdTrial_BeforeEdit);
            this.GrdTrial.CellChanged += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdTrial_CellChanged);
            this.GrdTrial.Click += new System.EventHandler(this.GrdTrial_Click_1);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(518, 24);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(127, 15);
            this.label8.TabIndex = 445;
            this.label8.Text = "Cost Center Category :";
            // 
            // CmbCostCentercategory
            // 
            this.CmbCostCentercategory.FormattingEnabled = true;
            this.CmbCostCentercategory.Location = new System.Drawing.Point(651, 20);
            this.CmbCostCentercategory.Name = "CmbCostCentercategory";
            this.CmbCostCentercategory.Size = new System.Drawing.Size(213, 23);
            this.CmbCostCentercategory.TabIndex = 1;
            this.CmbCostCentercategory.Tag = "";
            this.CmbCostCentercategory.SelectedIndexChanged += new System.EventHandler(this.CmbCostCentercategory_SelectedIndexChanged);
            this.CmbCostCentercategory.Enter += new System.EventHandler(this.CmbCostCentercategory_Enter);
            this.CmbCostCentercategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbCostCentercategory_KeyDown);
            this.CmbCostCentercategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbCostCentercategory_KeyPress);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Location = new System.Drawing.Point(47, 74);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(42, 15);
            this.label9.TabIndex = 447;
            this.label9.Text = "Code :";
            this.label9.Visible = false;
            // 
            // TxtCode
            // 
            this.TxtCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Enabled = false;
            this.TxtCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.Location = new System.Drawing.Point(94, 73);
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.Size = new System.Drawing.Size(62, 21);
            this.TxtCode.TabIndex = 448;
            this.TxtCode.Visible = false;
            // 
            // TxtAccyear
            // 
            this.TxtAccyear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccyear.Enabled = false;
            this.TxtAccyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccyear.Location = new System.Drawing.Point(155, 73);
            this.TxtAccyear.Name = "TxtAccyear";
            this.TxtAccyear.Size = new System.Drawing.Size(75, 21);
            this.TxtAccyear.TabIndex = 449;
            this.TxtAccyear.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label10.Location = new System.Drawing.Point(831, 526);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(109, 15);
            this.label10.TabIndex = 452;
            this.label10.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(435, 524);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCan
            // 
            this.BtnCan.BackColor = System.Drawing.Color.White;
            this.BtnCan.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCan.BackgroundImage")));
            this.BtnCan.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCan.ForeColor = System.Drawing.Color.White;
            this.BtnCan.Location = new System.Drawing.Point(513, 524);
            this.BtnCan.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnCan.Name = "BtnCan";
            this.BtnCan.Size = new System.Drawing.Size(75, 30);
            this.BtnCan.TabIndex = 7;
            this.BtnCan.Text = "&Cancel";
            this.BtnCan.UseVisualStyleBackColor = false;
            this.BtnCan.Click += new System.EventHandler(this.BtnCan_Click);
            // 
            // TpLedgerControl
            // 
            this.TpLedgerControl.Controls.Add(this.TpAdd);
            this.TpLedgerControl.Controls.Add(this.TpEdit);
            this.TpLedgerControl.Location = new System.Drawing.Point(-1, 0);
            this.TpLedgerControl.Name = "TpLedgerControl";
            this.TpLedgerControl.SelectedIndex = 0;
            this.TpLedgerControl.Size = new System.Drawing.Size(992, 586);
            this.TpLedgerControl.TabIndex = 0;
            this.TpLedgerControl.SelectedIndexChanged += new System.EventHandler(this.TpLedgerControl_SelectedIndexChanged);
            // 
            // TpAdd
            // 
            this.TpAdd.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TpAdd.Controls.Add(this.label13);
            this.TpAdd.Controls.Add(this.CmbType);
            this.TpAdd.Controls.Add(this.TxtCode);
            this.TpAdd.Controls.Add(this.label10);
            this.TpAdd.Controls.Add(this.BtnSubmit);
            this.TpAdd.Controls.Add(this.BtnProcess);
            this.TpAdd.Controls.Add(this.BtnCan);
            this.TpAdd.Controls.Add(this.GrdTrial);
            this.TpAdd.Controls.Add(this.label4);
            this.TpAdd.Controls.Add(this.TxtlocationCode);
            this.TpAdd.Controls.Add(this.label5);
            this.TpAdd.Controls.Add(this.TxtAccyear);
            this.TpAdd.Controls.Add(this.TxtPreparedByName);
            this.TpAdd.Controls.Add(this.Txtlocationname);
            this.TpAdd.Controls.Add(this.label9);
            this.TpAdd.Controls.Add(this.label6);
            this.TpAdd.Controls.Add(this.CmbCostCentercategory);
            this.TpAdd.Controls.Add(this.label8);
            this.TpAdd.Controls.Add(this.TxtCostcenterName);
            this.TpAdd.Controls.Add(this.ChkShowAll);
            this.TpAdd.Controls.Add(this.lblHelp);
            this.TpAdd.Controls.Add(this.label7);
            this.TpAdd.Controls.Add(this.TxtPreparedByCode);
            this.TpAdd.Controls.Add(this.TxtCostcenterCode);
            this.TpAdd.Location = new System.Drawing.Point(4, 24);
            this.TpAdd.Name = "TpAdd";
            this.TpAdd.Padding = new System.Windows.Forms.Padding(3);
            this.TpAdd.Size = new System.Drawing.Size(984, 558);
            this.TpAdd.TabIndex = 0;
            this.TpAdd.Text = "Add";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Location = new System.Drawing.Point(51, 24);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(39, 15);
            this.label13.TabIndex = 456;
            this.label13.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Location",
            "Cost Center"});
            this.CmbType.Location = new System.Drawing.Point(94, 20);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(213, 23);
            this.CmbType.TabIndex = 455;
            this.CmbType.Tag = "S CostCenter Category";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            this.CmbType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbType_KeyDown);
            this.CmbType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbType_KeyPress);
            // 
            // TpEdit
            // 
            this.TpEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.TpEdit.Controls.Add(this.FlxGrdRoleMaster);
            this.TpEdit.Controls.Add(this.GrbFilter);
            this.TpEdit.Controls.Add(this.BtnShowAll);
            this.TpEdit.Location = new System.Drawing.Point(4, 24);
            this.TpEdit.Name = "TpEdit";
            this.TpEdit.Padding = new System.Windows.Forms.Padding(3);
            this.TpEdit.Size = new System.Drawing.Size(984, 558);
            this.TpEdit.TabIndex = 1;
            this.TpEdit.Text = "Edit";
            // 
            // FlxGrdRoleMaster
            // 
            this.FlxGrdRoleMaster.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxGrdRoleMaster.AllowFiltering = true;
            this.FlxGrdRoleMaster.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxGrdRoleMaster.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdRoleMaster.ColumnInfo = resources.GetString("FlxGrdRoleMaster.ColumnInfo");
            this.FlxGrdRoleMaster.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdRoleMaster.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdRoleMaster.Location = new System.Drawing.Point(25, 72);
            this.FlxGrdRoleMaster.MinimumSize = new System.Drawing.Size(100, 57);
            this.FlxGrdRoleMaster.Name = "FlxGrdRoleMaster";
            this.FlxGrdRoleMaster.Rows.Count = 2;
            this.FlxGrdRoleMaster.Rows.DefaultSize = 20;
            this.FlxGrdRoleMaster.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.FlxGrdRoleMaster.Size = new System.Drawing.Size(953, 480);
            this.FlxGrdRoleMaster.StyleInfo = resources.GetString("FlxGrdRoleMaster.StyleInfo");
            this.FlxGrdRoleMaster.TabIndex = 20;
            this.FlxGrdRoleMaster.TabStop = false;
            this.FlxGrdRoleMaster.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxGrdRoleMaster_MouseClick);
            // 
            // GrbFilter
            // 
            this.GrbFilter.Controls.Add(this.TxtSLocationName);
            this.GrbFilter.Controls.Add(this.TxtsLocationCode);
            this.GrbFilter.Controls.Add(this.textBox2);
            this.GrbFilter.Controls.Add(this.label19);
            this.GrbFilter.Controls.Add(this.TxtSCostCenterName);
            this.GrbFilter.Controls.Add(this.label17);
            this.GrbFilter.Controls.Add(this.TxtsCostcenteCode);
            this.GrbFilter.Controls.Add(this.label18);
            this.GrbFilter.Controls.Add(this.label14);
            this.GrbFilter.Controls.Add(this.label15);
            this.GrbFilter.Controls.Add(this.LblF11);
            this.GrbFilter.Controls.Add(this.TxtSRoleCode);
            this.GrbFilter.Controls.Add(this.button1);
            this.GrbFilter.Controls.Add(this.TxtsMainCateCode);
            this.GrbFilter.Location = new System.Drawing.Point(164, 13);
            this.GrbFilter.Name = "GrbFilter";
            this.GrbFilter.Size = new System.Drawing.Size(668, 47);
            this.GrbFilter.TabIndex = 5;
            this.GrbFilter.TabStop = false;
            this.GrbFilter.Text = "Filter";
            this.GrbFilter.Visible = false;
            // 
            // TxtSLocationName
            // 
            this.TxtSLocationName.AcceptsReturn = true;
            this.TxtSLocationName.BackColor = System.Drawing.Color.White;
            this.TxtSLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationName.Location = new System.Drawing.Point(77, 26);
            this.TxtSLocationName.Name = "TxtSLocationName";
            this.TxtSLocationName.Size = new System.Drawing.Size(130, 23);
            this.TxtSLocationName.TabIndex = 6689;
            this.TxtSLocationName.DoubleClick += new System.EventHandler(this.TxtSLocationName_DoubleClick);
            this.TxtSLocationName.Enter += new System.EventHandler(this.TxtSLocationName_Enter);
            this.TxtSLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationName_KeyDown);
            this.TxtSLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationName_KeyPress);
            this.TxtSLocationName.Leave += new System.EventHandler(this.TxtSLocationName_Leave);
            // 
            // TxtsLocationCode
            // 
            this.TxtsLocationCode.AcceptsReturn = true;
            this.TxtsLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtsLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsLocationCode.Location = new System.Drawing.Point(77, 26);
            this.TxtsLocationCode.Name = "TxtsLocationCode";
            this.TxtsLocationCode.Size = new System.Drawing.Size(130, 23);
            this.TxtsLocationCode.TabIndex = 6688;
            // 
            // textBox2
            // 
            this.textBox2.AcceptsReturn = true;
            this.textBox2.BackColor = System.Drawing.Color.White;
            this.textBox2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox2.Location = new System.Drawing.Point(77, 26);
            this.textBox2.Name = "textBox2";
            this.textBox2.Size = new System.Drawing.Size(130, 23);
            this.textBox2.TabIndex = 6686;
            // 
            // label19
            // 
            this.label19.AutoSize = true;
            this.label19.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label19.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label19.Location = new System.Drawing.Point(11, 30);
            this.label19.Name = "label19";
            this.label19.Size = new System.Drawing.Size(62, 15);
            this.label19.TabIndex = 6687;
            this.label19.Text = "Location  :";
            // 
            // TxtSCostCenterName
            // 
            this.TxtSCostCenterName.AcceptsReturn = true;
            this.TxtSCostCenterName.BackColor = System.Drawing.Color.White;
            this.TxtSCostCenterName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCostCenterName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCostCenterName.Location = new System.Drawing.Point(359, 53);
            this.TxtSCostCenterName.Name = "TxtSCostCenterName";
            this.TxtSCostCenterName.Size = new System.Drawing.Size(151, 23);
            this.TxtSCostCenterName.TabIndex = 6684;
            this.TxtSCostCenterName.DoubleClick += new System.EventHandler(this.TxtSCostCenterName_DoubleClick);
            this.TxtSCostCenterName.Enter += new System.EventHandler(this.TxtSCostCenterName_Enter);
            this.TxtSCostCenterName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCostCenterName_KeyDown);
            this.TxtSCostCenterName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCostCenterName_KeyPress);
            this.TxtSCostCenterName.Leave += new System.EventHandler(this.TxtSCostCenterName_Leave);
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.ForeColor = System.Drawing.Color.Blue;
            this.label17.Location = new System.Drawing.Point(513, 59);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(55, 15);
            this.label17.TabIndex = 6683;
            this.label17.Text = "Press F1";
            this.label17.Visible = false;
            // 
            // TxtsCostcenteCode
            // 
            this.TxtsCostcenteCode.AcceptsReturn = true;
            this.TxtsCostcenteCode.BackColor = System.Drawing.Color.White;
            this.TxtsCostcenteCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsCostcenteCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsCostcenteCode.Location = new System.Drawing.Point(359, 53);
            this.TxtsCostcenteCode.Name = "TxtsCostcenteCode";
            this.TxtsCostcenteCode.Size = new System.Drawing.Size(151, 23);
            this.TxtsCostcenteCode.TabIndex = 6681;
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label18.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.Location = new System.Drawing.Point(268, 57);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(79, 15);
            this.label18.TabIndex = 6682;
            this.label18.Text = " Cost Conter :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Blue;
            this.label14.Location = new System.Drawing.Point(513, 27);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(55, 15);
            this.label14.TabIndex = 6680;
            this.label14.Text = "Press F1";
            this.label14.Visible = false;
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label15.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.Location = new System.Drawing.Point(221, 28);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(126, 15);
            this.label15.TabIndex = 6679;
            this.label15.Text = "CostCenter Category  :";
            // 
            // LblF11
            // 
            this.LblF11.AutoSize = true;
            this.LblF11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF11.ForeColor = System.Drawing.Color.Blue;
            this.LblF11.Location = new System.Drawing.Point(176, 59);
            this.LblF11.Name = "LblF11";
            this.LblF11.Size = new System.Drawing.Size(55, 15);
            this.LblF11.TabIndex = 6667;
            this.LblF11.Text = "Press F1";
            this.LblF11.Visible = false;
            // 
            // TxtSRoleCode
            // 
            this.TxtSRoleCode.AcceptsReturn = true;
            this.TxtSRoleCode.BackColor = System.Drawing.Color.White;
            this.TxtSRoleCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSRoleCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSRoleCode.Location = new System.Drawing.Point(359, 24);
            this.TxtSRoleCode.Name = "TxtSRoleCode";
            this.TxtSRoleCode.Size = new System.Drawing.Size(151, 23);
            this.TxtSRoleCode.TabIndex = 2;
            this.TxtSRoleCode.DoubleClick += new System.EventHandler(this.TxtSRoleCode_DoubleClick);
            this.TxtSRoleCode.Enter += new System.EventHandler(this.TxtSRoleCode_Enter);
            this.TxtSRoleCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSRoleCode_KeyDown);
            this.TxtSRoleCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSRoleCode_KeyPress);
            this.TxtSRoleCode.Leave += new System.EventHandler(this.TxtSRoleCode_Leave);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(575, 24);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 8;
            this.button1.Text = "&Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // TxtsMainCateCode
            // 
            this.TxtsMainCateCode.AcceptsReturn = true;
            this.TxtsMainCateCode.BackColor = System.Drawing.Color.White;
            this.TxtsMainCateCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsMainCateCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsMainCateCode.Location = new System.Drawing.Point(359, 24);
            this.TxtsMainCateCode.Name = "TxtsMainCateCode";
            this.TxtsMainCateCode.Size = new System.Drawing.Size(151, 23);
            this.TxtsMainCateCode.TabIndex = 6685;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(880, 25);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 9;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmLedgerMapping
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(993, 586);
            this.Controls.Add(this.TpLedgerControl);
            this.Controls.Add(this.dateTimePicker1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLedgerMapping";
            this.Tag = "Ledger Mapping";
            this.Text = "Ledger Mapping";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTrialBalance_FormClosing);
            this.Load += new System.EventHandler(this.FrmTrialBalance_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTrialBalance_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTrial)).EndInit();
            this.TpLedgerControl.ResumeLayout(false);
            this.TpAdd.ResumeLayout(false);
            this.TpAdd.PerformLayout();
            this.TpEdit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdRoleMaster)).EndInit();
            this.GrbFilter.ResumeLayout(false);
            this.GrbFilter.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtAccountYear;
     //   private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtlocationCode;
        private System.Windows.Forms.TextBox TxtPreparedByCode;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtPreparedByName;
        private System.Windows.Forms.TextBox Txtlocationname;
        private System.Windows.Forms.TextBox TxtCostcenterName;
        private System.Windows.Forms.TextBox TxtCostcenterCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.CheckBox ChkShowAll;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label lblHelp;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTrial;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.ComboBox CmbCostCentercategory;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.TextBox TxtCode;
        private System.Windows.Forms.TextBox TxtAccyear;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCan;
        private System.Windows.Forms.TabControl TpLedgerControl;
        private System.Windows.Forms.TabPage TpAdd;
        private System.Windows.Forms.TabPage TpEdit;
        private System.Windows.Forms.GroupBox GrbFilter;
        private System.Windows.Forms.Label LblF11;
        private System.Windows.Forms.TextBox TxtSRoleCode;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnShowAll;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdRoleMaster;
        private System.Windows.Forms.TextBox TxtSLocationName;
        private System.Windows.Forms.TextBox TxtsLocationCode;
        private System.Windows.Forms.TextBox textBox2;
        private System.Windows.Forms.Label label19;
        private System.Windows.Forms.TextBox TxtSCostCenterName;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.TextBox TxtsCostcenteCode;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.TextBox TxtsMainCateCode;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label13;

    }
}