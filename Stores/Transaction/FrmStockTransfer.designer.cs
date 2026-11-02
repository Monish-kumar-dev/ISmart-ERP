namespace SWOT_MFG
{
    partial class FrmStockTransfer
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmStockTransfer));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbSCGRN = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrpBox2 = new System.Windows.Forms.GroupBox();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.GrdSCGrn = new SWOT_MFG.DataGridViewEx();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column37 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.UOM = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtFromLoc = new System.Windows.Forms.TextBox();
            this.TxtToLoc = new System.Windows.Forms.TextBox();
            this.TxtFromLocName = new System.Windows.Forms.TextBox();
            this.TxtToLocName = new System.Windows.Forms.TextBox();
            this.LblS5 = new System.Windows.Forms.Label();
            this.label28 = new System.Windows.Forms.Label();
            this.label27 = new System.Windows.Forms.Label();
            this.LblHp = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtUnit = new System.Windows.Forms.TextBox();
            this.LblSCGrnDate = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtSTInwardNo = new System.Windows.Forms.TextBox();
            this.LblSCGrnNo = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.TxtSTInwardDate = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.GrpBox3 = new System.Windows.Forms.GroupBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label14 = new System.Windows.Forms.Label();
            this.GrdOperation = new System.Windows.Forms.DataGridView();
            this.TransferNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TransferDate = new SWOT_MFG.CalendarColumn();
            this.FromLocation = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.lblEdit = new System.Windows.Forms.Label();
            this.TxtInwardNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.calendarColumn1 = new SWOT_MFG.CalendarColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.calendarColumn2 = new SWOT_MFG.CalendarColumn();
            this.TbSCGRN.SuspendLayout();
            this.Add.SuspendLayout();
            this.GrpBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCGrn)).BeginInit();
            this.GrpBox1.SuspendLayout();
            this.GrpBox3.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).BeginInit();
            this.SuspendLayout();
            // 
            // TbSCGRN
            // 
            this.TbSCGRN.Controls.Add(this.Add);
            this.TbSCGRN.Controls.Add(this.Edit);
            resources.ApplyResources(this.TbSCGRN, "TbSCGRN");
            this.TbSCGRN.Name = "TbSCGRN";
            this.TbSCGRN.SelectedIndex = 0;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.GrpBox2);
            this.Add.Controls.Add(this.GrpBox1);
            this.Add.Controls.Add(this.GrpBox3);
            resources.ApplyResources(this.Add, "Add");
            this.Add.Name = "Add";
            // 
            // GrpBox2
            // 
            this.GrpBox2.Controls.Add(this.TxtRemarks);
            this.GrpBox2.Controls.Add(this.label1);
            this.GrpBox2.Controls.Add(this.LblHelp2);
            this.GrpBox2.Controls.Add(this.GrdSCGrn);
            resources.ApplyResources(this.GrpBox2, "GrpBox2");
            this.GrpBox2.Name = "GrpBox2";
            this.GrpBox2.TabStop = false;
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BackColor = System.Drawing.Color.White;
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtRemarks, "TxtRemarks");
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Tag = "";
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.Name = "label1";
            // 
            // LblHelp2
            // 
            resources.ApplyResources(this.LblHelp2, "LblHelp2");
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Name = "LblHelp2";
            // 
            // GrdSCGrn
            // 
            this.GrdSCGrn.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 9.75F);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSCGrn.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            resources.ApplyResources(this.GrdSCGrn, "GrdSCGrn");
            this.GrdSCGrn.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSCGrn.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column3,
            this.Column37,
            this.Column4,
            this.Column5,
            this.Column7,
            this.UOM});
            this.GrdSCGrn.GridColor = System.Drawing.Color.Black;
            this.GrdSCGrn.Name = "GrdSCGrn";
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle6.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle6.Font = new System.Drawing.Font("Calibri", 9.75F);
            dataGridViewCellStyle6.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle6.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle6.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle6.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdSCGrn.RowHeadersDefaultCellStyle = dataGridViewCellStyle6;
            this.GrdSCGrn.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSCGrn.Tag = "OSSSOOOOSOO";
            this.GrdSCGrn.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCGrn_CellContentClick);
            this.GrdSCGrn.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCGrn_CellDoubleClick);
            this.GrdSCGrn.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCGrn_CellEnter);
            this.GrdSCGrn.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSCGrn_CellLeave);
            this.GrdSCGrn.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSCGrn_RowsAdded);
            this.GrdSCGrn.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSCGrn_RowsRemoved);
            this.GrdSCGrn.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdSCGrn_KeyDown);
            this.GrdSCGrn.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdSCGrn_KeyPress);
            // 
            // Column3
            // 
            resources.ApplyResources(this.Column3, "Column3");
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            this.Column3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column37
            // 
            dataGridViewCellStyle2.BackColor = System.Drawing.Color.LightGray;
            this.Column37.DefaultCellStyle = dataGridViewCellStyle2;
            resources.ApplyResources(this.Column37, "Column37");
            this.Column37.Name = "Column37";
            this.Column37.ReadOnly = true;
            this.Column37.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column4
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.BackColor = System.Drawing.Color.LightGray;
            this.Column4.DefaultCellStyle = dataGridViewCellStyle3;
            resources.ApplyResources(this.Column4, "Column4");
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            this.Column4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column5
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle4.BackColor = System.Drawing.Color.LightGray;
            this.Column5.DefaultCellStyle = dataGridViewCellStyle4;
            resources.ApplyResources(this.Column5, "Column5");
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            this.Column5.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column7
            // 
            this.Column7.AllowNegative = false;
            this.Column7.DecimalLength = 2;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle5.Format = "F2";
            this.Column7.DefaultCellStyle = dataGridViewCellStyle5;
            resources.ApplyResources(this.Column7, "Column7");
            this.Column7.Name = "Column7";
            this.Column7.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column7.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // UOM
            // 
            resources.ApplyResources(this.UOM, "UOM");
            this.UOM.Name = "UOM";
            this.UOM.ReadOnly = true;
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.TxtLocationName);
            this.GrpBox1.Controls.Add(this.TxtLocationCode);
            this.GrpBox1.Controls.Add(this.TxtFromLoc);
            this.GrpBox1.Controls.Add(this.TxtToLoc);
            this.GrpBox1.Controls.Add(this.TxtFromLocName);
            this.GrpBox1.Controls.Add(this.TxtToLocName);
            this.GrpBox1.Controls.Add(this.LblS5);
            this.GrpBox1.Controls.Add(this.label28);
            this.GrpBox1.Controls.Add(this.label27);
            this.GrpBox1.Controls.Add(this.LblHp);
            this.GrpBox1.Controls.Add(this.label7);
            this.GrpBox1.Controls.Add(this.label8);
            this.GrpBox1.Controls.Add(this.label24);
            this.GrpBox1.Controls.Add(this.TxtUnit);
            this.GrpBox1.Controls.Add(this.LblSCGrnDate);
            this.GrpBox1.Controls.Add(this.DTP1);
            this.GrpBox1.Controls.Add(this.TxtSTInwardNo);
            this.GrpBox1.Controls.Add(this.LblSCGrnNo);
            this.GrpBox1.Controls.Add(this.TxtAccYear);
            this.GrpBox1.Controls.Add(this.LblS2);
            this.GrpBox1.Controls.Add(this.TxtSTInwardDate);
            this.GrpBox1.Controls.Add(this.LblS1);
            this.GrpBox1.Controls.Add(this.LblS4);
            resources.ApplyResources(this.GrpBox1, "GrpBox1");
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.TabStop = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtLocationName, "TxtLocationName");
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Tag = "S Location Name";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtLocationCode, "TxtLocationCode");
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // TxtFromLoc
            // 
            this.TxtFromLoc.BackColor = System.Drawing.Color.White;
            this.TxtFromLoc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromLoc.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtFromLoc, "TxtFromLoc");
            this.TxtFromLoc.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFromLoc.Name = "TxtFromLoc";
            this.TxtFromLoc.TabStop = false;
            this.TxtFromLoc.Tag = "S Location Code";
            this.TxtFromLoc.DoubleClick += new System.EventHandler(this.TxtFromLoc_DoubleClick);
            this.TxtFromLoc.Enter += new System.EventHandler(this.TxtFromLoc_Enter);
            this.TxtFromLoc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtFromLoc_KeyDown);
            this.TxtFromLoc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromLoc_KeyPress);
            this.TxtFromLoc.Leave += new System.EventHandler(this.TxtFromLoc_Leave);
            // 
            // TxtToLoc
            // 
            this.TxtToLoc.BackColor = System.Drawing.Color.White;
            this.TxtToLoc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToLoc.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtToLoc, "TxtToLoc");
            this.TxtToLoc.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtToLoc.Name = "TxtToLoc";
            this.TxtToLoc.ReadOnly = true;
            this.TxtToLoc.TabStop = false;
            this.TxtToLoc.Tag = "S Location Code";
            this.TxtToLoc.DoubleClick += new System.EventHandler(this.TxtToLoc_DoubleClick);
            this.TxtToLoc.Enter += new System.EventHandler(this.TxtToLoc_Enter);
            this.TxtToLoc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtToLoc_KeyDown);
            this.TxtToLoc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToLoc_KeyPress);
            this.TxtToLoc.Leave += new System.EventHandler(this.TxtToLoc_Leave);
            // 
            // TxtFromLocName
            // 
            this.TxtFromLocName.AcceptsReturn = true;
            this.TxtFromLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtFromLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromLocName.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtFromLocName, "TxtFromLocName");
            this.TxtFromLocName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFromLocName.Name = "TxtFromLocName";
            this.TxtFromLocName.Tag = "S Location Name";
            // 
            // TxtToLocName
            // 
            this.TxtToLocName.AcceptsReturn = true;
            this.TxtToLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtToLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToLocName.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtToLocName, "TxtToLocName");
            this.TxtToLocName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtToLocName.Name = "TxtToLocName";
            this.TxtToLocName.Tag = "S Location Name";
            // 
            // LblS5
            // 
            resources.ApplyResources(this.LblS5, "LblS5");
            this.LblS5.ForeColor = System.Drawing.Color.Blue;
            this.LblS5.Name = "LblS5";
            // 
            // label28
            // 
            resources.ApplyResources(this.label28, "label28");
            this.label28.Name = "label28";
            // 
            // label27
            // 
            resources.ApplyResources(this.label27, "label27");
            this.label27.Name = "label27";
            // 
            // LblHp
            // 
            resources.ApplyResources(this.LblHp, "LblHp");
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Name = "LblHp";
            // 
            // label7
            // 
            resources.ApplyResources(this.label7, "label7");
            this.label7.Name = "label7";
            // 
            // label8
            // 
            resources.ApplyResources(this.label8, "label8");
            this.label8.ForeColor = System.Drawing.Color.Blue;
            this.label8.Name = "label8";
            // 
            // label24
            // 
            resources.ApplyResources(this.label24, "label24");
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Name = "label24";
            // 
            // TxtUnit
            // 
            this.TxtUnit.BackColor = System.Drawing.Color.White;
            this.TxtUnit.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtUnit.Cursor = System.Windows.Forms.Cursors.IBeam;
            resources.ApplyResources(this.TxtUnit, "TxtUnit");
            this.TxtUnit.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtUnit.Name = "TxtUnit";
            this.TxtUnit.ReadOnly = true;
            this.TxtUnit.TabStop = false;
            this.TxtUnit.Tag = "";
            // 
            // LblSCGrnDate
            // 
            resources.ApplyResources(this.LblSCGrnDate, "LblSCGrnDate");
            this.LblSCGrnDate.Name = "LblSCGrnDate";
            // 
            // DTP1
            // 
            resources.ApplyResources(this.DTP1, "DTP1");
            this.DTP1.Name = "DTP1";
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtSTInwardNo
            // 
            this.TxtSTInwardNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtSTInwardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtSTInwardNo, "TxtSTInwardNo");
            this.TxtSTInwardNo.Name = "TxtSTInwardNo";
            this.TxtSTInwardNo.Tag = "";
            // 
            // LblSCGrnNo
            // 
            resources.ApplyResources(this.LblSCGrnNo, "LblSCGrnNo");
            this.LblSCGrnNo.Name = "LblSCGrnNo";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtAccYear, "TxtAccYear");
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Tag = "";
            // 
            // LblS2
            // 
            resources.ApplyResources(this.LblS2, "LblS2");
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Name = "LblS2";
            // 
            // TxtSTInwardDate
            // 
            this.TxtSTInwardDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtSTInwardDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtSTInwardDate, "TxtSTInwardDate");
            this.TxtSTInwardDate.Name = "TxtSTInwardDate";
            this.TxtSTInwardDate.Tag = "";
            // 
            // LblS1
            // 
            resources.ApplyResources(this.LblS1, "LblS1");
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Name = "LblS1";
            // 
            // LblS4
            // 
            resources.ApplyResources(this.LblS4, "LblS4");
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Name = "LblS4";
            this.LblS4.Click += new System.EventHandler(this.LblS4_Click);
            // 
            // GrpBox3
            // 
            this.GrpBox3.Controls.Add(this.LblMandatory);
            this.GrpBox3.Controls.Add(this.BtnCancel);
            this.GrpBox3.Controls.Add(this.BtnSubmit);
            resources.ApplyResources(this.GrpBox3, "GrpBox3");
            this.GrpBox3.Name = "GrpBox3";
            this.GrpBox3.TabStop = false;
            // 
            // LblMandatory
            // 
            resources.ApplyResources(this.LblMandatory, "LblMandatory");
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Name = "LblMandatory";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnCancel, "BtnCancel");
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnSubmit, "BtnSubmit");
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.label14);
            this.Edit.Controls.Add(this.GrdOperation);
            this.Edit.Controls.Add(this.lblEdit);
            this.Edit.Controls.Add(this.TxtInwardNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            resources.ApplyResources(this.Edit, "Edit");
            this.Edit.Name = "Edit";
            // 
            // label14
            // 
            resources.ApplyResources(this.label14, "label14");
            this.label14.Name = "label14";
            // 
            // GrdOperation
            // 
            this.GrdOperation.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("Calibri", 9.75F);
            dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdOperation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle7;
            resources.ApplyResources(this.GrdOperation, "GrdOperation");
            this.GrdOperation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdOperation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.TransferNo,
            this.TransferDate,
            this.FromLocation,
            this.Column1,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdOperation.GridColor = System.Drawing.Color.Black;
            this.GrdOperation.Name = "GrdOperation";
            this.GrdOperation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdOperation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdOperation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdOperation_CellContentClick);
            this.GrdOperation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdOperation_RowsAdded);
            this.GrdOperation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdOperation_RowsRemoved);
            // 
            // TransferNo
            // 
            this.TransferNo.DataPropertyName = "TransferNo";
            resources.ApplyResources(this.TransferNo, "TransferNo");
            this.TransferNo.Name = "TransferNo";
            this.TransferNo.ReadOnly = true;
            this.TransferNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // TransferDate
            // 
            this.TransferDate.DataPropertyName = "TransferDate";
            resources.ApplyResources(this.TransferDate, "TransferDate");
            this.TransferDate.Name = "TransferDate";
            this.TransferDate.ReadOnly = true;
            // 
            // FromLocation
            // 
            this.FromLocation.DataPropertyName = "FromLocation";
            resources.ApplyResources(this.FromLocation, "FromLocation");
            this.FromLocation.Name = "FromLocation";
            this.FromLocation.ReadOnly = true;
            this.FromLocation.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column1
            // 
            this.Column1.DataPropertyName = "ToLocation";
            resources.ApplyResources(this.Column1, "Column1");
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            // 
            // dataGridViewImageColumn1
            // 
            resources.ApplyResources(this.dataGridViewImageColumn1, "dataGridViewImageColumn1");
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.ReadOnly = true;
            this.dataGridViewImageColumn1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // dataGridViewImageColumn2
            // 
            resources.ApplyResources(this.dataGridViewImageColumn2, "dataGridViewImageColumn2");
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.ReadOnly = true;
            this.dataGridViewImageColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // lblEdit
            // 
            resources.ApplyResources(this.lblEdit, "lblEdit");
            this.lblEdit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.lblEdit.ForeColor = System.Drawing.Color.Blue;
            this.lblEdit.Name = "lblEdit";
            // 
            // TxtInwardNo
            // 
            this.TxtInwardNo.BackColor = System.Drawing.Color.White;
            this.TxtInwardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            resources.ApplyResources(this.TxtInwardNo, "TxtInwardNo");
            this.TxtInwardNo.Name = "TxtInwardNo";
            this.TxtInwardNo.ReadOnly = true;
            this.TxtInwardNo.Tag = "";
            this.TxtInwardNo.TextChanged += new System.EventHandler(this.TxtInwardNo_TextChanged);
            this.TxtInwardNo.DoubleClick += new System.EventHandler(this.TxtInwardNo_DoubleClick);
            this.TxtInwardNo.Enter += new System.EventHandler(this.TxtInwardNo_Enter);
            this.TxtInwardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInwardNo_KeyDown);
            this.TxtInwardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInwardNo_KeyPress);
            this.TxtInwardNo.Leave += new System.EventHandler(this.TxtInwardNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            resources.ApplyResources(this.BtnShowAll, "BtnShowAll");
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn1
            // 
            resources.ApplyResources(this.dataGridViewTextBoxColumn1, "dataGridViewTextBoxColumn1");
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // calendarColumn1
            // 
            resources.ApplyResources(this.calendarColumn1, "calendarColumn1");
            this.calendarColumn1.Name = "calendarColumn1";
            this.calendarColumn1.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn2
            // 
            resources.ApplyResources(this.dataGridViewTextBoxColumn2, "dataGridViewTextBoxColumn2");
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // calendarColumn2
            // 
            resources.ApplyResources(this.calendarColumn2, "calendarColumn2");
            this.calendarColumn2.Name = "calendarColumn2";
            this.calendarColumn2.ReadOnly = true;
            this.calendarColumn2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // FrmStockTransfer
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.TbSCGRN);
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmStockTransfer";
            this.Tag = "Stock Transfer WorkCenter";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmStockTransfer_FormClosing);
            this.Load += new System.EventHandler(this.FrmStockTransfer_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmStockTransfer_KeyPress);
            this.TbSCGRN.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.GrpBox2.ResumeLayout(false);
            this.GrpBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSCGrn)).EndInit();
            this.GrpBox1.ResumeLayout(false);
            this.GrpBox1.PerformLayout();
            this.GrpBox3.ResumeLayout(false);
            this.GrpBox3.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdOperation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbSCGRN;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox GrpBox2;
        private System.Windows.Forms.Label LblHelp2;
        private SWOT_MFG.DataGridViewEx GrdSCGrn;
        private System.Windows.Forms.GroupBox GrpBox3;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.DataGridView GrdOperation;
        private System.Windows.Forms.Label lblEdit;
        private System.Windows.Forms.TextBox TxtInwardNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Label LblS5;
        private System.Windows.Forms.Label label28;
        private System.Windows.Forms.Label label27;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        public System.Windows.Forms.Label label24;
        public System.Windows.Forms.TextBox TxtUnit;
        private System.Windows.Forms.Label LblSCGrnDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtSTInwardNo;
        private System.Windows.Forms.Label LblSCGrnNo;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.TextBox TxtSTInwardDate;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtToLocName;
        public System.Windows.Forms.TextBox TxtToLoc;
        public System.Windows.Forms.TextBox TxtFromLocName;
        public System.Windows.Forms.TextBox TxtFromLoc;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private CalendarColumn calendarColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private CalendarColumn calendarColumn2;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column37;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private TNumEditDataGridViewColumn Column7;
        private System.Windows.Forms.DataGridViewTextBoxColumn UOM;
        private System.Windows.Forms.DataGridViewTextBoxColumn TransferNo;
        private CalendarColumn TransferDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn FromLocation;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
    }
}