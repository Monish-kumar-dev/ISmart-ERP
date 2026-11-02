namespace SWOT_MFG
{
    partial class FrmSummaryRpts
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSummaryRpts));
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.LblItemCode = new System.Windows.Forms.Label();
            this.LblGrnNo = new System.Windows.Forms.Label();
            this.LblScCode = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.TxtSupplierCode = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtSupplierName = new System.Windows.Forms.TextBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtInspectionNo = new System.Windows.Forms.TextBox();
            this.LblIInspNo = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtMainGroupName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSubGroupName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtJc = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtMainGroupCode = new System.Windows.Forms.TextBox();
            this.TxtSubGroupCode = new System.Windows.Forms.TextBox();
            this.LblF1Help = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtRetItemName = new System.Windows.Forms.TextBox();
            this.TxtRetItemCode = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.ColumnInfo = "0,0,0,0,0,100,Columns:";
            this.c1FlexGrid1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.c1FlexGrid1.Location = new System.Drawing.Point(15, 126);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.Count = 1;
            this.c1FlexGrid1.Rows.DefaultSize = 20;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1236, 428);
            this.c1FlexGrid1.StyleInfo = resources.GetString("c1FlexGrid1.StyleInfo");
            this.c1FlexGrid1.TabIndex = 0;
            this.c1FlexGrid1.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.c1FlexGrid1_AfterSort);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(6, 46);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(60, 15);
            this.label1.TabIndex = 1;
            this.label1.Text = "Location :";
            this.label1.Click += new System.EventHandler(this.label1_Click);
            // 
            // LblItemCode
            // 
            this.LblItemCode.AutoSize = true;
            this.LblItemCode.Location = new System.Drawing.Point(938, 76);
            this.LblItemCode.Name = "LblItemCode";
            this.LblItemCode.Size = new System.Drawing.Size(37, 15);
            this.LblItemCode.TabIndex = 2;
            this.LblItemCode.Text = "Item :";
            // 
            // LblGrnNo
            // 
            this.LblGrnNo.AutoSize = true;
            this.LblGrnNo.Location = new System.Drawing.Point(13, 76);
            this.LblGrnNo.Name = "LblGrnNo";
            this.LblGrnNo.Size = new System.Drawing.Size(52, 15);
            this.LblGrnNo.TabIndex = 3;
            this.LblGrnNo.Text = "Grn No :";
            // 
            // LblScCode
            // 
            this.LblScCode.AutoSize = true;
            this.LblScCode.Location = new System.Drawing.Point(615, 102);
            this.LblScCode.Name = "LblScCode";
            this.LblScCode.Size = new System.Drawing.Size(91, 15);
            this.LblScCode.TabIndex = 4;
            this.LblScCode.Text = "SubContractor :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(68, 43);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(89, 21);
            this.TxtLocationCode.TabIndex = 5;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter_1);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave_1);
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Location = new System.Drawing.Point(68, 73);
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.Size = new System.Drawing.Size(256, 21);
            this.TxtGrnNo.TabIndex = 6;
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.Enter += new System.EventHandler(this.TxtGrnNo_Enter);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            this.TxtGrnNo.Leave += new System.EventHandler(this.TxtGrnNo_Leave);
            // 
            // TxtSupplierCode
            // 
            this.TxtSupplierCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSupplierCode.Location = new System.Drawing.Point(710, 99);
            this.TxtSupplierCode.Name = "TxtSupplierCode";
            this.TxtSupplierCode.Size = new System.Drawing.Size(75, 21);
            this.TxtSupplierCode.TabIndex = 7;
            this.TxtSupplierCode.DoubleClick += new System.EventHandler(this.TxtSupplierCode_DoubleClick);
            this.TxtSupplierCode.Enter += new System.EventHandler(this.TxtSupplierCode_Enter);
            this.TxtSupplierCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSupplierCode_KeyDown);
            this.TxtSupplierCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSupplierCode_KeyPress);
            this.TxtSupplierCode.Leave += new System.EventHandler(this.TxtSupplierCode_Leave);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Location = new System.Drawing.Point(979, 73);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(95, 21);
            this.TxtItemCode.TabIndex = 8;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(157, 43);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.Size = new System.Drawing.Size(165, 21);
            this.TxtLocationName.TabIndex = 9;
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(1073, 73);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.Size = new System.Drawing.Size(164, 21);
            this.TxtItemName.TabIndex = 10;
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            // 
            // TxtSupplierName
            // 
            this.TxtSupplierName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSupplierName.Location = new System.Drawing.Point(782, 99);
            this.TxtSupplierName.Name = "TxtSupplierName";
            this.TxtSupplierName.Size = new System.Drawing.Size(150, 21);
            this.TxtSupplierName.TabIndex = 11;
            this.TxtSupplierName.TextChanged += new System.EventHandler(this.TxtSupplierName_TextChanged);
            this.TxtSupplierName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSupplierName_KeyDown);
            this.TxtSupplierName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSupplierName_KeyPress);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1141, 41);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(91, 25);
            this.btnRefresh.TabIndex = 128;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1039, 41);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(92, 25);
            this.BtnProcess.TabIndex = 129;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(817, 12);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 136;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(693, 14);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 135;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(748, 12);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 134;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(622, 14);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 133;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(719, 15);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 132;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(576, 17);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 131;
            this.LblFrom.Text = "From :";
            // 
            // TxtInspectionNo
            // 
            this.TxtInspectionNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInspectionNo.Location = new System.Drawing.Point(710, 41);
            this.TxtInspectionNo.Name = "TxtInspectionNo";
            this.TxtInspectionNo.Size = new System.Drawing.Size(222, 21);
            this.TxtInspectionNo.TabIndex = 139;
            this.TxtInspectionNo.DoubleClick += new System.EventHandler(this.TxtInspNo_DoubleClick);
            this.TxtInspectionNo.Enter += new System.EventHandler(this.TxtInspectionNo_Enter);
            this.TxtInspectionNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInspNo_KeyDown);
            this.TxtInspectionNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInspNo_KeyPress);
            this.TxtInspectionNo.Leave += new System.EventHandler(this.TxtInspectionNo_Leave);
            // 
            // LblIInspNo
            // 
            this.LblIInspNo.AutoSize = true;
            this.LblIInspNo.Location = new System.Drawing.Point(618, 44);
            this.LblIInspNo.Name = "LblIInspNo";
            this.LblIInspNo.Size = new System.Drawing.Size(88, 15);
            this.LblIInspNo.TabIndex = 138;
            this.LblIInspNo.Text = "Inspection No :";
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1141, 10);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(91, 25);
            this.button1.TabIndex = 435;
            this.button1.Text = "&Print";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1039, 10);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(92, 25);
            this.BtnExport.TabIndex = 434;
            this.BtnExport.Text = "Export &Excel";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(895, 12);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(117, 23);
            this.CmbPrint.TabIndex = 433;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Supplier Inspection",
            "SubContractor Inspection",
            "Final Inspection",
            "Material Return",
            "Inprocess Inspection",
            "SalesReturnInspection",
            "StockTransferInspection",
            "Production Inspection"});
            this.CmbType.Location = new System.Drawing.Point(68, 11);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(254, 23);
            this.CmbType.TabIndex = 436;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(27, 15);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 15);
            this.label6.TabIndex = 437;
            this.label6.Text = "Type :";
            // 
            // TxtMainGroupName
            // 
            this.TxtMainGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupName.Location = new System.Drawing.Point(426, 46);
            this.TxtMainGroupName.Name = "TxtMainGroupName";
            this.TxtMainGroupName.Size = new System.Drawing.Size(186, 21);
            this.TxtMainGroupName.TabIndex = 439;
            this.TxtMainGroupName.DoubleClick += new System.EventHandler(this.TxtMainGroupName_DoubleClick);
            this.TxtMainGroupName.Enter += new System.EventHandler(this.TxtMainGroupName_Enter);
            this.TxtMainGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainGroupName_KeyDown);
            this.TxtMainGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupName_KeyPress);
            this.TxtMainGroupName.Leave += new System.EventHandler(this.TxtMainGroupName_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(347, 47);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(78, 15);
            this.label2.TabIndex = 438;
            this.label2.Text = "Main Group :";
            // 
            // TxtSubGroupName
            // 
            this.TxtSubGroupName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupName.Location = new System.Drawing.Point(426, 73);
            this.TxtSubGroupName.Name = "TxtSubGroupName";
            this.TxtSubGroupName.Size = new System.Drawing.Size(186, 21);
            this.TxtSubGroupName.TabIndex = 441;
            this.TxtSubGroupName.DoubleClick += new System.EventHandler(this.TxtSubGroupName_DoubleClick);
            this.TxtSubGroupName.Enter += new System.EventHandler(this.TxtSubGroupName_Enter);
            this.TxtSubGroupName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubGroupName_KeyDown);
            this.TxtSubGroupName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubGroupName_KeyPress);
            this.TxtSubGroupName.Leave += new System.EventHandler(this.TxtSubGroupName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(350, 74);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(72, 15);
            this.label3.TabIndex = 440;
            this.label3.Text = "Sub Group :";
            // 
            // TxtJc
            // 
            this.TxtJc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJc.Location = new System.Drawing.Point(426, 13);
            this.TxtJc.Name = "TxtJc";
            this.TxtJc.Size = new System.Drawing.Size(55, 21);
            this.TxtJc.TabIndex = 442;
            this.TxtJc.DoubleClick += new System.EventHandler(this.TxtJc_DoubleClick);
            this.TxtJc.Enter += new System.EventHandler(this.TxtJc_Enter);
            this.TxtJc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJc_KeyDown);
            this.TxtJc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJc_KeyPress);
            this.TxtJc.Leave += new System.EventHandler(this.TxtJc_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(376, 16);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(46, 15);
            this.label4.TabIndex = 443;
            this.label4.Text = "JC No :";
            // 
            // TxtMainGroupCode
            // 
            this.TxtMainGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainGroupCode.Location = new System.Drawing.Point(486, 46);
            this.TxtMainGroupCode.Name = "TxtMainGroupCode";
            this.TxtMainGroupCode.Size = new System.Drawing.Size(53, 21);
            this.TxtMainGroupCode.TabIndex = 444;
            // 
            // TxtSubGroupCode
            // 
            this.TxtSubGroupCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubGroupCode.Location = new System.Drawing.Point(486, 73);
            this.TxtSubGroupCode.Name = "TxtSubGroupCode";
            this.TxtSubGroupCode.Size = new System.Drawing.Size(53, 21);
            this.TxtSubGroupCode.TabIndex = 445;
            // 
            // LblF1Help
            // 
            this.LblF1Help.AutoSize = true;
            this.LblF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Help.Location = new System.Drawing.Point(483, 17);
            this.LblF1Help.Name = "LblF1Help";
            this.LblF1Help.Size = new System.Drawing.Size(55, 15);
            this.LblF1Help.TabIndex = 6660;
            this.LblF1Help.Text = "Press F1";
            this.LblF1Help.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(269, 99);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(77, 15);
            this.label5.TabIndex = 6661;
            this.label5.Text = "Return Item :";
            // 
            // TxtRetItemName
            // 
            this.TxtRetItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRetItemName.Location = new System.Drawing.Point(444, 98);
            this.TxtRetItemName.Name = "TxtRetItemName";
            this.TxtRetItemName.Size = new System.Drawing.Size(164, 21);
            this.TxtRetItemName.TabIndex = 6667;
            // 
            // TxtRetItemCode
            // 
            this.TxtRetItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRetItemCode.Location = new System.Drawing.Point(350, 98);
            this.TxtRetItemCode.Name = "TxtRetItemCode";
            this.TxtRetItemCode.Size = new System.Drawing.Size(95, 21);
            this.TxtRetItemCode.TabIndex = 6666;
            this.TxtRetItemCode.DoubleClick += new System.EventHandler(this.TxtRetItemCode_DoubleClick);
            this.TxtRetItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRetItemCode_KeyDown);
            this.TxtRetItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRetItemCode_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(629, 74);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(78, 15);
            this.label7.TabIndex = 6668;
            this.label7.Text = "JobCard No :";
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Location = new System.Drawing.Point(710, 72);
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.Size = new System.Drawing.Size(222, 21);
            this.TxtJobCardNo.TabIndex = 6669;
            this.TxtJobCardNo.DoubleClick += new System.EventHandler(this.TxtJobCardNo_DoubleClick);
            this.TxtJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCardNo_KeyDown);
            this.TxtJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCardNo_KeyPress);
            // 
            // FrmSummaryRpts
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1267, 559);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.TxtJobCardNo);
            this.Controls.Add(this.TxtRetItemName);
            this.Controls.Add(this.TxtRetItemCode);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.LblF1Help);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.TxtJc);
            this.Controls.Add(this.TxtSubGroupName);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.TxtMainGroupName);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.LblIInspNo);
            this.Controls.Add(this.DTP2);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.TxtSupplierName);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.TxtSupplierCode);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblScCode);
            this.Controls.Add(this.LblGrnNo);
            this.Controls.Add(this.LblItemCode);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.TxtGrnNo);
            this.Controls.Add(this.TxtInspectionNo);
            this.Controls.Add(this.TxtMainGroupCode);
            this.Controls.Add(this.TxtSubGroupCode);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmSummaryRpts";
            this.Text = "Inspection Summary ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSummaryRpts_FormClosing);
            this.Load += new System.EventHandler(this.FrmRecInspRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblItemCode;
        private System.Windows.Forms.Label LblGrnNo;
        private System.Windows.Forms.Label LblScCode;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.TextBox TxtSupplierCode;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtSupplierName;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.TextBox TxtInspectionNo;
        private System.Windows.Forms.Label LblIInspNo;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtMainGroupName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtSubGroupName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtJc;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtMainGroupCode;
        private System.Windows.Forms.TextBox TxtSubGroupCode;
        private System.Windows.Forms.Label LblF1Help;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtRetItemName;
        private System.Windows.Forms.TextBox TxtRetItemCode;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtJobCardNo;
    }
}