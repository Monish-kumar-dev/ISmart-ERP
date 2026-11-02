namespace SWOT_MFG
{
    partial class FrmApprovalStatus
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmApprovalStatus));
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdApproval = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtTotalReq = new System.Windows.Forms.TextBox();
            this.TxtApp = new System.Windows.Forms.TextBox();
            this.TxtRej = new System.Windows.Forms.TextBox();
            this.TxtPend = new System.Windows.Forms.TextBox();
            this.txtDepartmentName = new System.Windows.Forms.TextBox();
            this.LblDep = new System.Windows.Forms.Label();
            this.LblRequestType = new System.Windows.Forms.Label();
            this.txtEmployee = new System.Windows.Forms.TextBox();
            this.TxtRequestNo = new System.Windows.Forms.TextBox();
            this.LblEmployee = new System.Windows.Forms.Label();
            this.LblRequestNo = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.Dtp1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.txtDepCode = new System.Windows.Forms.TextBox();
            this.txtEmpCode = new System.Windows.Forms.TextBox();
            this.CmbStatus = new System.Windows.Forms.ComboBox();
            this.LblStatusType = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1080, 4);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(45, 31);
            this.BtnExcelExport.TabIndex = 454;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.BackColor = System.Drawing.Color.LimeGreen;
            this.btnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnRefresh.ForeColor = System.Drawing.Color.White;
            this.btnRefresh.Location = new System.Drawing.Point(989, 4);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(85, 31);
            this.btnRefresh.TabIndex = 453;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.UseVisualStyleBackColor = false;
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.LimeGreen;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(900, 4);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(85, 31);
            this.BtnProcess.TabIndex = 452;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdApproval
            // 
            this.GrdApproval.AllowFiltering = true;
            this.GrdApproval.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdApproval.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdApproval.BackColorAlternate = System.Drawing.Color.GhostWhite;
            this.GrdApproval.BackColorBkg = System.Drawing.Color.Lavender;
            this.GrdApproval.BackColorFixed = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.GrdApproval.BackColorSel = System.Drawing.Color.Teal;
            this.GrdApproval.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdApproval.Cols = 11;
            this.GrdApproval.ColumnInfo = resources.GetString("GrdApproval.ColumnInfo");
            this.GrdApproval.FixedCols = 0;
            this.GrdApproval.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdApproval.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdApproval.ForeColorFixed = System.Drawing.Color.White;
            this.GrdApproval.ForeColorSel = System.Drawing.Color.PaleGreen;
            this.GrdApproval.GridColor = System.Drawing.Color.RoyalBlue;
            this.GrdApproval.GridColorFixed = System.Drawing.Color.Black;
            this.GrdApproval.Location = new System.Drawing.Point(3, 73);
            this.GrdApproval.Name = "GrdApproval";
            this.GrdApproval.NodeClosedPicture = null;
            this.GrdApproval.NodeOpenPicture = null;
            this.GrdApproval.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdApproval.OutlineCol = 0;
            this.GrdApproval.Rows = 1;
            this.GrdApproval.Size = new System.Drawing.Size(1121, 374);
            this.GrdApproval.StyleInfo = resources.GetString("GrdApproval.StyleInfo");
            this.GrdApproval.TabIndex = 455;
            this.GrdApproval.Tree.Column = 0;
            this.GrdApproval.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdApproval.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdApproval.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.GrdApproval_AfterSort);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Purple;
            this.label1.Location = new System.Drawing.Point(99, 456);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(104, 15);
            this.label1.TabIndex = 456;
            this.label1.Text = "Total Request :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Purple;
            this.label2.Location = new System.Drawing.Point(376, 456);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(74, 15);
            this.label2.TabIndex = 457;
            this.label2.Text = "Approved :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Purple;
            this.label3.Location = new System.Drawing.Point(642, 456);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(72, 15);
            this.label3.TabIndex = 458;
            this.label3.Text = "Rejected :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Purple;
            this.label4.Location = new System.Drawing.Point(835, 456);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(68, 15);
            this.label4.TabIndex = 459;
            this.label4.Text = "Pending :";
            // 
            // TxtTotalReq
            // 
            this.TxtTotalReq.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalReq.Enabled = false;
            this.TxtTotalReq.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalReq.Location = new System.Drawing.Point(209, 453);
            this.TxtTotalReq.Name = "TxtTotalReq";
            this.TxtTotalReq.Size = new System.Drawing.Size(67, 21);
            this.TxtTotalReq.TabIndex = 460;
            // 
            // TxtApp
            // 
            this.TxtApp.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApp.Enabled = false;
            this.TxtApp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApp.Location = new System.Drawing.Point(468, 455);
            this.TxtApp.Name = "TxtApp";
            this.TxtApp.Size = new System.Drawing.Size(71, 21);
            this.TxtApp.TabIndex = 461;
            // 
            // TxtRej
            // 
            this.TxtRej.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRej.Enabled = false;
            this.TxtRej.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRej.Location = new System.Drawing.Point(720, 455);
            this.TxtRej.Name = "TxtRej";
            this.TxtRej.Size = new System.Drawing.Size(68, 21);
            this.TxtRej.TabIndex = 462;
            // 
            // TxtPend
            // 
            this.TxtPend.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPend.Enabled = false;
            this.TxtPend.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPend.Location = new System.Drawing.Point(909, 454);
            this.TxtPend.Name = "TxtPend";
            this.TxtPend.Size = new System.Drawing.Size(65, 21);
            this.TxtPend.TabIndex = 463;
            // 
            // txtDepartmentName
            // 
            this.txtDepartmentName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtDepartmentName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDepartmentName.Location = new System.Drawing.Point(392, 46);
            this.txtDepartmentName.Name = "txtDepartmentName";
            this.txtDepartmentName.Size = new System.Drawing.Size(199, 21);
            this.txtDepartmentName.TabIndex = 467;
            this.txtDepartmentName.DoubleClick += new System.EventHandler(this.txtDepartmentName_DoubleClick);
            this.txtDepartmentName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtDepartmentName_KeyDown);
            this.txtDepartmentName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtDepartmentName_KeyPress);
            // 
            // LblDep
            // 
            this.LblDep.AutoSize = true;
            this.LblDep.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDep.ForeColor = System.Drawing.Color.Purple;
            this.LblDep.Location = new System.Drawing.Point(299, 46);
            this.LblDep.Name = "LblDep";
            this.LblDep.Size = new System.Drawing.Size(90, 15);
            this.LblDep.TabIndex = 465;
            this.LblDep.Text = "Department :";
            // 
            // LblRequestType
            // 
            this.LblRequestType.AutoSize = true;
            this.LblRequestType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestType.ForeColor = System.Drawing.Color.Purple;
            this.LblRequestType.Location = new System.Drawing.Point(4, 10);
            this.LblRequestType.Name = "LblRequestType";
            this.LblRequestType.Size = new System.Drawing.Size(98, 15);
            this.LblRequestType.TabIndex = 464;
            this.LblRequestType.Text = "Request Type:";
            // 
            // txtEmployee
            // 
            this.txtEmployee.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEmployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEmployee.Location = new System.Drawing.Point(685, 44);
            this.txtEmployee.Name = "txtEmployee";
            this.txtEmployee.Size = new System.Drawing.Size(199, 21);
            this.txtEmployee.TabIndex = 472;
            this.txtEmployee.DoubleClick += new System.EventHandler(this.txtEmployee_DoubleClick);
            this.txtEmployee.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtEmployee_KeyDown);
            this.txtEmployee.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtEmployee_KeyPress);
            // 
            // TxtRequestNo
            // 
            this.TxtRequestNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRequestNo.Location = new System.Drawing.Point(108, 42);
            this.TxtRequestNo.Name = "TxtRequestNo";
            this.TxtRequestNo.Size = new System.Drawing.Size(169, 21);
            this.TxtRequestNo.TabIndex = 471;
            this.TxtRequestNo.TextChanged += new System.EventHandler(this.TxtRequestNo_TextChanged);
            this.TxtRequestNo.DoubleClick += new System.EventHandler(this.TxtRequestNo_DoubleClick);
            this.TxtRequestNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRequestNo_KeyDown);
            this.TxtRequestNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRequestNo_KeyPress);
            // 
            // LblEmployee
            // 
            this.LblEmployee.AutoSize = true;
            this.LblEmployee.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployee.ForeColor = System.Drawing.Color.Purple;
            this.LblEmployee.Location = new System.Drawing.Point(604, 46);
            this.LblEmployee.Name = "LblEmployee";
            this.LblEmployee.Size = new System.Drawing.Size(78, 15);
            this.LblEmployee.TabIndex = 470;
            this.LblEmployee.Text = "Employee :";
            // 
            // LblRequestNo
            // 
            this.LblRequestNo.AutoSize = true;
            this.LblRequestNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRequestNo.ForeColor = System.Drawing.Color.Purple;
            this.LblRequestNo.Location = new System.Drawing.Point(16, 46);
            this.LblRequestNo.Name = "LblRequestNo";
            this.LblRequestNo.Size = new System.Drawing.Size(86, 15);
            this.LblRequestNo.TabIndex = 469;
            this.LblRequestNo.Text = "Request No:";
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Leave Request",
            "Permission",
            "OD Request"});
            this.CmbType.Location = new System.Drawing.Point(105, 7);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 473;
            this.CmbType.SelectedValueChanged += new System.EventHandler(this.CmbType_SelectedValueChanged);
            // 
            // Dtp2
            // 
            this.Dtp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Dtp2.Location = new System.Drawing.Point(754, 7);
            this.Dtp2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(18, 21);
            this.Dtp2.TabIndex = 477;
            this.Dtp2.TabStop = false;
            this.Dtp2.Value = new System.DateTime(2016, 3, 8, 11, 26, 0, 0);
            this.Dtp2.ValueChanged += new System.EventHandler(this.Dtp2_ValueChanged);
            this.Dtp2.Validated += new System.EventHandler(this.Dtp2_Validated);
            // 
            // Dtp1
            // 
            this.Dtp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Dtp1.Location = new System.Drawing.Point(465, 7);
            this.Dtp1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Dtp1.Name = "Dtp1";
            this.Dtp1.Size = new System.Drawing.Size(18, 21);
            this.Dtp1.TabIndex = 476;
            this.Dtp1.TabStop = false;
            this.Dtp1.Value = new System.DateTime(2019, 7, 31, 0, 0, 0, 0);
            this.Dtp1.ValueChanged += new System.EventHandler(this.Dtp1_ValueChanged);
            this.Dtp1.Validated += new System.EventHandler(this.Dtp1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(685, 7);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(88, 21);
            this.TxtTo.TabIndex = 480;
            this.TxtTo.Tag = "";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(392, 7);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(88, 21);
            this.TxtFrom.TabIndex = 479;
            this.TxtFrom.Tag = "";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.Color.Purple;
            this.LblTo.Location = new System.Drawing.Point(617, 11);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(65, 15);
            this.LblTo.TabIndex = 475;
            this.LblTo.Text = "To Date :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.Color.Purple;
            this.LblFrom.Location = new System.Drawing.Point(308, 11);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(82, 15);
            this.LblFrom.TabIndex = 474;
            this.LblFrom.Text = "From Date :";
            // 
            // txtDepCode
            // 
            this.txtDepCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtDepCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDepCode.Location = new System.Drawing.Point(469, 229);
            this.txtDepCode.Name = "txtDepCode";
            this.txtDepCode.Size = new System.Drawing.Size(199, 21);
            this.txtDepCode.TabIndex = 481;
            this.txtDepCode.Visible = false;
            // 
            // txtEmpCode
            // 
            this.txtEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEmpCode.Location = new System.Drawing.Point(792, 17);
            this.txtEmpCode.Name = "txtEmpCode";
            this.txtEmpCode.Size = new System.Drawing.Size(48, 21);
            this.txtEmpCode.TabIndex = 482;
            this.txtEmpCode.Visible = false;
            // 
            // CmbStatus
            // 
            this.CmbStatus.FormattingEnabled = true;
            this.CmbStatus.Items.AddRange(new object[] {
            "Approved",
            "Pending",
            "Cancelled"});
            this.CmbStatus.Location = new System.Drawing.Point(994, 42);
            this.CmbStatus.Name = "CmbStatus";
            this.CmbStatus.Size = new System.Drawing.Size(121, 21);
            this.CmbStatus.TabIndex = 484;
            // 
            // LblStatusType
            // 
            this.LblStatusType.AutoSize = true;
            this.LblStatusType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStatusType.ForeColor = System.Drawing.Color.Purple;
            this.LblStatusType.Location = new System.Drawing.Point(906, 45);
            this.LblStatusType.Name = "LblStatusType";
            this.LblStatusType.Size = new System.Drawing.Size(85, 15);
            this.LblStatusType.TabIndex = 483;
            this.LblStatusType.Text = "Status Type:";
            // 
            // FrmApprovalStatus
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1136, 479);
            this.Controls.Add(this.CmbStatus);
            this.Controls.Add(this.LblStatusType);
            this.Controls.Add(this.Dtp2);
            this.Controls.Add(this.Dtp1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.txtEmployee);
            this.Controls.Add(this.TxtRequestNo);
            this.Controls.Add(this.LblEmployee);
            this.Controls.Add(this.LblRequestNo);
            this.Controls.Add(this.txtDepartmentName);
            this.Controls.Add(this.LblDep);
            this.Controls.Add(this.LblRequestType);
            this.Controls.Add(this.TxtPend);
            this.Controls.Add(this.TxtRej);
            this.Controls.Add(this.TxtApp);
            this.Controls.Add(this.TxtTotalReq);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.GrdApproval);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.btnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.txtEmpCode);
            this.Controls.Add(this.txtDepCode);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Name = "FrmApprovalStatus";
            this.Text = "Approval Status ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmApprovalStatus_FormClosing);
            this.Load += new System.EventHandler(this.FrmApprovalStatus_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmApprovalStatus_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdApproval)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdApproval;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtTotalReq;
        private System.Windows.Forms.TextBox TxtApp;
        private System.Windows.Forms.TextBox TxtRej;
        private System.Windows.Forms.TextBox TxtPend;
        private System.Windows.Forms.TextBox txtDepartmentName;
        private System.Windows.Forms.Label LblDep;
        private System.Windows.Forms.Label LblRequestType;
        private System.Windows.Forms.TextBox txtEmployee;
        private System.Windows.Forms.TextBox TxtRequestNo;
        private System.Windows.Forms.Label LblEmployee;
        private System.Windows.Forms.Label LblRequestNo;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.DateTimePicker Dtp1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.TextBox txtDepCode;
        private System.Windows.Forms.TextBox txtEmpCode;
        private System.Windows.Forms.ComboBox CmbStatus;
        private System.Windows.Forms.Label LblStatusType;
    }
}