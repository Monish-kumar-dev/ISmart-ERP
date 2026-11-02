namespace SWOT_MFG
{
    partial class FrmSpare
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSpare));
            this.lblsparecode = new System.Windows.Forms.Label();
            this.lblstock = new System.Windows.Forms.Label();
            this.TxtMachineCode = new System.Windows.Forms.TextBox();
            this.TxtMachineName = new System.Windows.Forms.TextBox();
            this.TxtMaintenanceType = new System.Windows.Forms.TextBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.LblDelRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblInsRow = new System.Windows.Forms.Label();
            this.TbCtrl = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblItem = new System.Windows.Forms.Label();
            this.LblMain = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GVSpare = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbMaintenanceType = new System.Windows.Forms.ComboBox();
            this.lblitemname = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.cmbPageSize = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblHelp2 = new System.Windows.Forms.Label();
            this.TxtSMachineCode = new System.Windows.Forms.TextBox();
            this.GrdType = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrl.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GVSpare)).BeginInit();
            this.Edit.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).BeginInit();
            this.SuspendLayout();
            // 
            // lblsparecode
            // 
            this.lblsparecode.AutoSize = true;
            this.lblsparecode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblsparecode.Location = new System.Drawing.Point(586, 17);
            this.lblsparecode.Name = "lblsparecode";
            this.lblsparecode.Size = new System.Drawing.Size(74, 15);
            this.lblsparecode.TabIndex = 7;
            this.lblsparecode.Tag = "";
            this.lblsparecode.Text = "Item Name :";
            this.lblsparecode.Visible = false;
            // 
            // lblstock
            // 
            this.lblstock.AutoSize = true;
            this.lblstock.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblstock.Location = new System.Drawing.Point(5, 17);
            this.lblstock.Name = "lblstock";
            this.lblstock.Size = new System.Drawing.Size(176, 15);
            this.lblstock.TabIndex = 10;
            this.lblstock.Text = " Maintenance Category Name :";
            this.lblstock.Visible = false;
            // 
            // TxtMachineCode
            // 
            this.TxtMachineCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMachineCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMachineCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMachineCode.Location = new System.Drawing.Point(672, 15);
            this.TxtMachineCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMachineCode.MaxLength = 100;
            this.TxtMachineCode.Name = "TxtMachineCode";
            this.TxtMachineCode.ReadOnly = true;
            this.TxtMachineCode.Size = new System.Drawing.Size(250, 21);
            this.TxtMachineCode.TabIndex = 2;
            this.TxtMachineCode.Tag = "";
            this.TxtMachineCode.Visible = false;
            this.TxtMachineCode.DoubleClick += new System.EventHandler(this.TxtMachineCode_DoubleClick);
            this.TxtMachineCode.Enter += new System.EventHandler(this.TxtMachineCode_Enter);
            this.TxtMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMachineCode_KeyDown);
            this.TxtMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMachineCode_KeyPress);
            this.TxtMachineCode.Leave += new System.EventHandler(this.TxtMachineCode_Leave);
            this.TxtMachineCode.Validated += new System.EventHandler(this.TxtMachineCode_Validated);
            // 
            // TxtMachineName
            // 
            this.TxtMachineName.BackColor = System.Drawing.Color.LightGray;
            this.TxtMachineName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMachineName.Enabled = false;
            this.TxtMachineName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMachineName.Location = new System.Drawing.Point(1092, 15);
            this.TxtMachineName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMachineName.MaxLength = 150;
            this.TxtMachineName.Name = "TxtMachineName";
            this.TxtMachineName.Size = new System.Drawing.Size(109, 21);
            this.TxtMachineName.TabIndex = 3;
            this.TxtMachineName.Tag = "";
            this.TxtMachineName.Visible = false;
            // 
            // TxtMaintenanceType
            // 
            this.TxtMaintenanceType.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMaintenanceType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMaintenanceType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMaintenanceType.Location = new System.Drawing.Point(190, 7);
            this.TxtMaintenanceType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtMaintenanceType.MaxLength = 11;
            this.TxtMaintenanceType.Name = "TxtMaintenanceType";
            this.TxtMaintenanceType.ReadOnly = true;
            this.TxtMaintenanceType.Size = new System.Drawing.Size(198, 21);
            this.TxtMaintenanceType.TabIndex = 1;
            this.TxtMaintenanceType.Tag = "";
            this.TxtMaintenanceType.Visible = false;
            this.TxtMaintenanceType.DoubleClick += new System.EventHandler(this.TxtMaintenanceType_DoubleClick);
            this.TxtMaintenanceType.Enter += new System.EventHandler(this.TxtMaintenanceType_Enter);
            this.TxtMaintenanceType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMaintenanceType_KeyDown);
            this.TxtMaintenanceType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMaintenanceType_KeyPress);
            this.TxtMaintenanceType.Leave += new System.EventHandler(this.TxtMaintenanceType_Leave);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(659, 18);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 15;
            this.LblS1.Text = "*";
            this.LblS1.Visible = false;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(1075, 18);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 14;
            this.LblS2.Text = "*";
            this.LblS2.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(1161, 455);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(109, 15);
            this.label3.TabIndex = 11;
            this.label3.Text = "* Mandatory Fields";
            // 
            // LblDelRow
            // 
            this.LblDelRow.AutoSize = true;
            this.LblDelRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDelRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDelRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDelRow.Location = new System.Drawing.Point(1003, 15);
            this.LblDelRow.Name = "LblDelRow";
            this.LblDelRow.Size = new System.Drawing.Size(139, 15);
            this.LblDelRow.TabIndex = 12;
            this.LblDelRow.Text = "Press F2 To Delete Row";
            this.LblDelRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(73, 11);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(58, 15);
            this.LblHelp1.TabIndex = 13;
            this.LblHelp1.Text = "Press F1 ";
            this.LblHelp1.Visible = false;
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(180, 18);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(12, 15);
            this.LblS3.TabIndex = 20;
            this.LblS3.Text = "*";
            this.LblS3.Visible = false;
            // 
            // LblInsRow
            // 
            this.LblInsRow.AutoSize = true;
            this.LblInsRow.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInsRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsRow.Location = new System.Drawing.Point(520, 15);
            this.LblInsRow.Name = "LblInsRow";
            this.LblInsRow.Size = new System.Drawing.Size(133, 15);
            this.LblInsRow.TabIndex = 21;
            this.LblInsRow.Text = "Press F3 To Insert Row";
            this.LblInsRow.Visible = false;
            // 
            // TbCtrl
            // 
            this.TbCtrl.Controls.Add(this.Add);
            this.TbCtrl.Controls.Add(this.Edit);
            this.TbCtrl.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrl.Location = new System.Drawing.Point(3, 2);
            this.TbCtrl.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbCtrl.Name = "TbCtrl";
            this.TbCtrl.SelectedIndex = 0;
            this.TbCtrl.Size = new System.Drawing.Size(1285, 505);
            this.TbCtrl.TabIndex = 22;
            this.TbCtrl.SelectedIndexChanged += new System.EventHandler(this.tabControl1_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.LblItem);
            this.Add.Controls.Add(this.LblMain);
            this.Add.Controls.Add(this.LblHelp1);
            this.Add.Controls.Add(this.LblInsRow);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.lblstock);
            this.Add.Controls.Add(this.LblDelRow);
            this.Add.Controls.Add(this.TxtMachineCode);
            this.Add.Controls.Add(this.TxtMachineName);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtMaintenanceType);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.GVSpare);
            this.Add.Controls.Add(this.CmbMaintenanceType);
            this.Add.Controls.Add(this.lblitemname);
            this.Add.Controls.Add(this.lblsparecode);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(1277, 477);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.ForeColor = System.Drawing.Color.Blue;
            this.LblItem.Location = new System.Drawing.Point(929, 18);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(58, 15);
            this.LblItem.TabIndex = 32;
            this.LblItem.Text = "Press F1 ";
            this.LblItem.Visible = false;
            // 
            // LblMain
            // 
            this.LblMain.AutoSize = true;
            this.LblMain.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblMain.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMain.ForeColor = System.Drawing.Color.Blue;
            this.LblMain.Location = new System.Drawing.Point(394, 18);
            this.LblMain.Name = "LblMain";
            this.LblMain.Size = new System.Drawing.Size(58, 15);
            this.LblMain.TabIndex = 30;
            this.LblMain.Text = "Press F1 ";
            this.LblMain.Visible = false;
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(644, 439);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(558, 439);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            this.BtnSubmit.Validated += new System.EventHandler(this.BtnSubmit_Validated);
            // 
            // GVSpare
            // 
            this.GVSpare.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GVSpare.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GVSpare.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GVSpare.ColumnInfo = resources.GetString("GVSpare.ColumnInfo");
            this.GVSpare.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GVSpare.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GVSpare.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GVSpare.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GVSpare.Location = new System.Drawing.Point(6, 36);
            this.GVSpare.MinimumSize = new System.Drawing.Size(100, 57);
            this.GVSpare.Name = "GVSpare";
            this.GVSpare.Rows.Count = 2;
            this.GVSpare.Rows.DefaultSize = 20;
            this.GVSpare.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GVSpare.Size = new System.Drawing.Size(1268, 395);
            this.GVSpare.StyleInfo = resources.GetString("GVSpare.StyleInfo");
            this.GVSpare.TabIndex = 4;
            this.GVSpare.TabStop = false;
            this.GVSpare.Tag = "SSSSOONSSSO";
            this.GVSpare.Click += new System.EventHandler(this.GVSpare_Click);
            this.GVSpare.Enter += new System.EventHandler(this.GVSpare_Enter);
            this.GVSpare.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GVSpare_KeyDown);
            this.GVSpare.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GVSpare_KeyPress);
            this.GVSpare.Leave += new System.EventHandler(this.GVSpare_Leave);
            this.GVSpare.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GVSpare_MouseClick);
            this.GVSpare.MouseDoubleClick += new System.Windows.Forms.MouseEventHandler(this.GVSpare_MouseDoubleClick);
            // 
            // CmbMaintenanceType
            // 
            this.CmbMaintenanceType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.Simple;
            this.CmbMaintenanceType.FormattingEnabled = true;
            this.CmbMaintenanceType.Items.AddRange(new object[] {
            "Machine Maintenance",
            "Tool Maintenance"});
            this.CmbMaintenanceType.Location = new System.Drawing.Point(195, 18);
            this.CmbMaintenanceType.Name = "CmbMaintenanceType";
            this.CmbMaintenanceType.Size = new System.Drawing.Size(35, 10);
            this.CmbMaintenanceType.TabIndex = 27;
            this.CmbMaintenanceType.Tag = "";
            this.CmbMaintenanceType.Visible = false;
            // 
            // lblitemname
            // 
            this.lblitemname.AutoSize = true;
            this.lblitemname.Location = new System.Drawing.Point(1003, 17);
            this.lblitemname.Name = "lblitemname";
            this.lblitemname.Size = new System.Drawing.Size(74, 15);
            this.lblitemname.TabIndex = 31;
            this.lblitemname.Text = "Item Name :";
            this.lblitemname.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.BtnProcess);
            this.Edit.Controls.Add(this.textBox1);
            this.Edit.Controls.Add(this.cmbPageSize);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.groupBox1);
            this.Edit.Controls.Add(this.label1);
            this.Edit.Controls.Add(this.LblHelp2);
            this.Edit.Controls.Add(this.TxtSMachineCode);
            this.Edit.Controls.Add(this.GrdType);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(1277, 477);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(918, 10);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 58;
            this.BtnProcess.Text = "&Get";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(640, 439);
            this.textBox1.MaxLength = 9;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 26);
            this.textBox1.TabIndex = 33;
            this.textBox1.TabStop = false;
            this.textBox1.Visible = false;
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.textBox1.Validated += new System.EventHandler(this.textBox1_Validated);
            // 
            // cmbPageSize
            // 
            this.cmbPageSize.AutoCompleteCustomSource.AddRange(new string[] {
            "5",
            "10",
            "15",
            "20",
            "25"});
            this.cmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPageSize.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cmbPageSize.FormattingEnabled = true;
            this.cmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "75",
            "100"});
            this.cmbPageSize.Location = new System.Drawing.Point(1025, 441);
            this.cmbPageSize.Name = "cmbPageSize";
            this.cmbPageSize.Size = new System.Drawing.Size(56, 23);
            this.cmbPageSize.TabIndex = 32;
            this.cmbPageSize.SelectedIndexChanged += new System.EventHandler(this.cmbPageSize_SelectedIndexChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.label7.Location = new System.Drawing.Point(954, 445);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(69, 15);
            this.label7.TabIndex = 30;
            this.label7.Text = "Page Size :";
            // 
            // groupBox1
            // 
            this.groupBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox1.Controls.Add(this.Page);
            this.groupBox1.Controls.Add(this.BtnPrevious);
            this.groupBox1.Controls.Add(this.BtnFirst);
            this.groupBox1.Controls.Add(this.BtnNext);
            this.groupBox1.Controls.Add(this.BtnLast);
            this.groupBox1.Controls.Add(this.BtnGo);
            this.groupBox1.Controls.Add(this.TxtPageNo);
            this.groupBox1.Controls.Add(this.lblPageDesc);
            this.groupBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(195, 428);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(310, 42);
            this.groupBox1.TabIndex = 31;
            this.groupBox1.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.Page.Location = new System.Drawing.Point(180, 17);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "|";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnPrevious.Location = new System.Drawing.Point(5, 15);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 20);
            this.BtnPrevious.TabIndex = 10;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnFirst.Location = new System.Drawing.Point(33, 15);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 20);
            this.BtnFirst.TabIndex = 12;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnNext.Location = new System.Drawing.Point(61, 15);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 20);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnLast.Location = new System.Drawing.Point(89, 15);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 20);
            this.BtnLast.TabIndex = 13;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.BtnGo.Location = new System.Drawing.Point(263, 14);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(35, 23);
            this.BtnGo.TabIndex = 16;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(117, 15);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Multiline = true;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(61, 22);
            this.TxtPageNo.TabIndex = 15;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.lblPageDesc.Location = new System.Drawing.Point(178, 7);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(298, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(77, 15);
            this.label1.TabIndex = 17;
            this.label1.Tag = "";
            this.label1.Text = "Item Name  :";
            // 
            // LblHelp2
            // 
            this.LblHelp2.AutoSize = true;
            this.LblHelp2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblHelp2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp2.Location = new System.Drawing.Point(533, 21);
            this.LblHelp2.Name = "LblHelp2";
            this.LblHelp2.Size = new System.Drawing.Size(55, 15);
            this.LblHelp2.TabIndex = 18;
            this.LblHelp2.Text = "Press F1";
            this.LblHelp2.Visible = false;
            // 
            // TxtSMachineCode
            // 
            this.TxtSMachineCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSMachineCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSMachineCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSMachineCode.Location = new System.Drawing.Point(377, 18);
            this.TxtSMachineCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSMachineCode.MaxLength = 100;
            this.TxtSMachineCode.Name = "TxtSMachineCode";
            this.TxtSMachineCode.Size = new System.Drawing.Size(151, 21);
            this.TxtSMachineCode.TabIndex = 16;
            this.TxtSMachineCode.Tag = "";
            this.TxtSMachineCode.DoubleClick += new System.EventHandler(this.TxtSSpareCode_DoubleClick);
            this.TxtSMachineCode.Enter += new System.EventHandler(this.TxtSSpareCode_Enter);
            this.TxtSMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSpareCode_KeyDown);
            this.TxtSMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSpareCode_KeyPress);
            this.TxtSMachineCode.Leave += new System.EventHandler(this.TxtSSpareCode_Leave);
            // 
            // GrdType
            // 
            this.GrdType.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdType.AllowEditing = false;
            this.GrdType.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdType.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdType.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdType.ColumnInfo = resources.GetString("GrdType.ColumnInfo");
            this.GrdType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdType.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdType.Location = new System.Drawing.Point(195, 49);
            this.GrdType.MinimumSize = new System.Drawing.Size(100, 57);
            this.GrdType.Name = "GrdType";
            this.GrdType.Rows.Count = 2;
            this.GrdType.Rows.DefaultSize = 20;
            this.GrdType.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdType.Size = new System.Drawing.Size(886, 373);
            this.GrdType.StyleInfo = resources.GetString("GrdType.StyleInfo");
            this.GrdType.TabIndex = 29;
            this.GrdType.TabStop = false;
            this.GrdType.MouseClick += new System.Windows.Forms.MouseEventHandler(this.GrdType_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(1008, 10);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 27;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Spare Code";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Width = 150;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "Spare Name";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 200;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Machine No";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column1.Width = 150;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Machine Name";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Column2.Width = 300;
            // 
            // FrmSpare
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1289, 507);
            this.Controls.Add(this.TbCtrl);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ForeColor = System.Drawing.Color.Black;
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSpare";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Spare Mapping";
            this.Text = "Spare Mapping";
            this.Activated += new System.EventHandler(this.FrmSpare_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSpare_FormClosing);
            this.Load += new System.EventHandler(this.FrmSpare_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmSpare_KeyPress);
            this.TbCtrl.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GVSpare)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label lblsparecode;
        private System.Windows.Forms.Label lblstock;
        private System.Windows.Forms.TextBox TxtMachineCode;
        private System.Windows.Forms.TextBox TxtMachineName;
        private System.Windows.Forms.TextBox TxtMaintenanceType;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblDelRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblInsRow;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.TabControl TbCtrl;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblHelp2;
        private System.Windows.Forms.TextBox TxtSMachineCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private C1.Win.C1FlexGrid.C1FlexGrid GVSpare;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdType;
        private System.Windows.Forms.ComboBox CmbMaintenanceType;
        private System.Windows.Forms.ComboBox cmbPageSize;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.Label LblMain;
        private System.Windows.Forms.Label lblitemname;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblItem;
    }
}