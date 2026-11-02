namespace SWOT_MFG
{
    partial class FrmBreakDownReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBreakDownReport));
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
            this.dtTo = new System.Windows.Forms.DateTimePicker();
            this.dtfrom = new System.Windows.Forms.DateTimePicker();
            this.txttodt = new System.Windows.Forms.TextBox();
            this.txtfromdt = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.cmbtype = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.txtmachineId = new System.Windows.Forms.TextBox();
            this.txtmachineName = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.txtEntryNo = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.txtpriority = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.txtProblem = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label10 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label16 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtCompleted = new System.Windows.Forms.TextBox();
            this.TxtAck = new System.Windows.Forms.TextBox();
            this.TxtPend = new System.Windows.Forms.TextBox();
            this.TxtTotal = new System.Windows.Forms.TextBox();
            this.GrpReport.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).BeginInit();
            this.groupBox1.SuspendLayout();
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
            this.GrpReport.Location = new System.Drawing.Point(0, 132);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1305, 432);
            this.GrpReport.TabIndex = 2;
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
            this.GrdGrnSumm.Location = new System.Drawing.Point(4, 17);
            this.GrdGrnSumm.Name = "GrdGrnSumm";
            this.GrdGrnSumm.Rows.Count = 2;
            this.GrdGrnSumm.Rows.DefaultSize = 20;
            this.GrdGrnSumm.Size = new System.Drawing.Size(1297, 411);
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
            // dtTo
            // 
            this.dtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.dtTo.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dtTo.Location = new System.Drawing.Point(676, 29);
            this.dtTo.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.dtTo.Name = "dtTo";
            this.dtTo.Size = new System.Drawing.Size(19, 21);
            this.dtTo.TabIndex = 6698;
            this.dtTo.TabStop = false;
            this.dtTo.ValueChanged += new System.EventHandler(this.dtTo_ValueChanged);
            this.dtTo.Validated += new System.EventHandler(this.dtTo_Validated);
            // 
            // dtfrom
            // 
            this.dtfrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.dtfrom.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dtfrom.Location = new System.Drawing.Point(509, 28);
            this.dtfrom.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.dtfrom.Name = "dtfrom";
            this.dtfrom.Size = new System.Drawing.Size(20, 21);
            this.dtfrom.TabIndex = 6696;
            this.dtfrom.TabStop = false;
            this.dtfrom.ValueChanged += new System.EventHandler(this.dtfrom_ValueChanged);
            this.dtfrom.Validated += new System.EventHandler(this.dtfrom_Validated);
            // 
            // txttodt
            // 
            this.txttodt.AcceptsReturn = true;
            this.txttodt.BackColor = System.Drawing.SystemColors.Window;
            this.txttodt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txttodt.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.txttodt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txttodt.ForeColor = System.Drawing.SystemColors.WindowText;
            this.txttodt.Location = new System.Drawing.Point(597, 29);
            this.txttodt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txttodt.MaxLength = 75;
            this.txttodt.Name = "txttodt";
            this.txttodt.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.txttodt.Size = new System.Drawing.Size(99, 20);
            this.txttodt.TabIndex = 6697;
            this.txttodt.Tag = "";
            this.txttodt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txttodt_KeyPress);
            // 
            // txtfromdt
            // 
            this.txtfromdt.BackColor = System.Drawing.Color.White;
            this.txtfromdt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtfromdt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtfromdt.Location = new System.Drawing.Point(420, 28);
            this.txtfromdt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.txtfromdt.Name = "txtfromdt";
            this.txtfromdt.Size = new System.Drawing.Size(99, 20);
            this.txtfromdt.TabIndex = 6695;
            this.txtfromdt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtfromdt_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(536, 30);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 6694;
            this.label2.Text = "To Date :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(348, 30);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(71, 15);
            this.label3.TabIndex = 6693;
            this.label3.Text = "From Date :";
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(1122, 18);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(90, 25);
            this.BtnExcelExport.TabIndex = 6703;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1218, 19);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 6702;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1220, 49);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(78, 25);
            this.btnRefresh.TabIndex = 6700;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1124, 49);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 25);
            this.BtnProcess.TabIndex = 6701;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(68, 32);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(37, 13);
            this.label4.TabIndex = 6704;
            this.label4.Text = "Type :";
            // 
            // cmbtype
            // 
            this.cmbtype.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbtype.FormattingEnabled = true;
            this.cmbtype.Items.AddRange(new object[] {
            "Pending",
            "Waiting For Acknowledge",
            "Completed",
            "Summary"});
            this.cmbtype.Location = new System.Drawing.Point(111, 29);
            this.cmbtype.Name = "cmbtype";
            this.cmbtype.Size = new System.Drawing.Size(231, 21);
            this.cmbtype.TabIndex = 6705;
            this.cmbtype.SelectedIndexChanged += new System.EventHandler(this.cmbtype_SelectedIndexChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(4, 60);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(101, 13);
            this.label5.TabIndex = 6706;
            this.label5.Text = "Machine ID/Name :";
            // 
            // txtmachineId
            // 
            this.txtmachineId.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtmachineId.Location = new System.Drawing.Point(111, 58);
            this.txtmachineId.Name = "txtmachineId";
            this.txtmachineId.Size = new System.Drawing.Size(106, 20);
            this.txtmachineId.TabIndex = 6707;
            this.txtmachineId.DoubleClick += new System.EventHandler(this.txtmachineId_DoubleClick);
            this.txtmachineId.Enter += new System.EventHandler(this.txtmachineId_Enter);
            this.txtmachineId.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtmachineId_KeyDown);
            this.txtmachineId.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtmachineId_KeyPress);
            this.txtmachineId.Leave += new System.EventHandler(this.txtmachineId_Leave);
            // 
            // txtmachineName
            // 
            this.txtmachineName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtmachineName.Location = new System.Drawing.Point(209, 58);
            this.txtmachineName.Name = "txtmachineName";
            this.txtmachineName.Size = new System.Drawing.Size(269, 20);
            this.txtmachineName.TabIndex = 6708;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(722, 31);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(54, 13);
            this.label6.TabIndex = 6709;
            this.label6.Text = "Entry No :";
            // 
            // txtEntryNo
            // 
            this.txtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEntryNo.Location = new System.Drawing.Point(782, 29);
            this.txtEntryNo.Name = "txtEntryNo";
            this.txtEntryNo.Size = new System.Drawing.Size(246, 20);
            this.txtEntryNo.TabIndex = 6710;
            this.txtEntryNo.DoubleClick += new System.EventHandler(this.txtEntryNo_DoubleClick);
            this.txtEntryNo.Enter += new System.EventHandler(this.txtEntryNo_Enter);
            this.txtEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtEntryNo_KeyDown);
            this.txtEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtEntryNo_KeyPress);
            this.txtEntryNo.Leave += new System.EventHandler(this.txtEntryNo_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(548, 61);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(44, 13);
            this.label7.TabIndex = 6711;
            this.label7.Text = "Priority :";
            // 
            // txtpriority
            // 
            this.txtpriority.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtpriority.Location = new System.Drawing.Point(598, 58);
            this.txtpriority.Name = "txtpriority";
            this.txtpriority.Size = new System.Drawing.Size(155, 20);
            this.txtpriority.TabIndex = 6712;
            this.txtpriority.DoubleClick += new System.EventHandler(this.txtpriority_DoubleClick);
            this.txtpriority.Enter += new System.EventHandler(this.txtpriority_Enter);
            this.txtpriority.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtpriority_KeyDown);
            this.txtpriority.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtpriority_KeyPress);
            this.txtpriority.Leave += new System.EventHandler(this.txtpriority_Leave);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(816, 61);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(51, 13);
            this.label8.TabIndex = 6713;
            this.label8.Text = "Problem :";
            // 
            // txtProblem
            // 
            this.txtProblem.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtProblem.Location = new System.Drawing.Point(873, 58);
            this.txtProblem.Name = "txtProblem";
            this.txtProblem.Size = new System.Drawing.Size(155, 20);
            this.txtProblem.TabIndex = 6714;
            this.txtProblem.DoubleClick += new System.EventHandler(this.txtProblem_DoubleClick);
            this.txtProblem.Enter += new System.EventHandler(this.txtProblem_Enter);
            this.txtProblem.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtProblem_KeyDown);
            this.txtProblem.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtProblem_KeyPress);
            this.txtProblem.Leave += new System.EventHandler(this.txtProblem_Leave);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.Color.Blue;
            this.label9.Location = new System.Drawing.Point(1034, 64);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(51, 14);
            this.label9.TabIndex = 6715;
            this.label9.Text = "Press F1";
            this.label9.Visible = false;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(1034, 32);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(51, 14);
            this.label10.TabIndex = 6716;
            this.label10.Text = "Press F1";
            this.label10.Visible = false;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(484, 60);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(51, 14);
            this.label11.TabIndex = 6717;
            this.label11.Text = "Press F1";
            this.label11.Visible = false;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(759, 61);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(51, 14);
            this.label12.TabIndex = 6718;
            this.label12.Text = "Press F1";
            this.label12.Visible = false;
            this.label12.Click += new System.EventHandler(this.label12_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label16);
            this.groupBox1.Controls.Add(this.label15);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.TxtCompleted);
            this.groupBox1.Controls.Add(this.TxtAck);
            this.groupBox1.Controls.Add(this.TxtPend);
            this.groupBox1.Controls.Add(this.TxtTotal);
            this.groupBox1.Controls.Add(this.label9);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.txtProblem);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.txtEntryNo);
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.txtpriority);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.btnRefresh);
            this.groupBox1.Controls.Add(this._btnPrint);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1305, 132);
            this.groupBox1.TabIndex = 6719;
            this.groupBox1.TabStop = false;
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.ForeColor = System.Drawing.Color.OrangeRed;
            this.label16.Location = new System.Drawing.Point(823, 89);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(105, 20);
            this.label16.TabIndex = 6725;
            this.label16.Text = "Completed :";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.OrangeRed;
            this.label15.Location = new System.Drawing.Point(466, 89);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(222, 20);
            this.label15.TabIndex = 6724;
            this.label15.Text = "Waiting For Acknowledge :";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.OrangeRed;
            this.label14.Location = new System.Drawing.Point(272, 89);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(84, 20);
            this.label14.TabIndex = 6723;
            this.label14.Text = "Pending :";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 12F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.OrangeRed;
            this.label13.Location = new System.Drawing.Point(10, 89);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(153, 20);
            this.label13.TabIndex = 6720;
            this.label13.Text = "Total Breakdown :";
            this.label13.Click += new System.EventHandler(this.label13_Click);
            // 
            // TxtCompleted
            // 
            this.TxtCompleted.BackColor = System.Drawing.Color.LimeGreen;
            this.TxtCompleted.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCompleted.Font = new System.Drawing.Font("Times New Roman", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCompleted.Location = new System.Drawing.Point(938, 86);
            this.TxtCompleted.Multiline = true;
            this.TxtCompleted.Name = "TxtCompleted";
            this.TxtCompleted.Size = new System.Drawing.Size(62, 28);
            this.TxtCompleted.TabIndex = 6722;
            this.TxtCompleted.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // TxtAck
            // 
            this.TxtAck.BackColor = System.Drawing.Color.Gold;
            this.TxtAck.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAck.Font = new System.Drawing.Font("Times New Roman", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAck.Location = new System.Drawing.Point(697, 86);
            this.TxtAck.Multiline = true;
            this.TxtAck.Name = "TxtAck";
            this.TxtAck.Size = new System.Drawing.Size(56, 28);
            this.TxtAck.TabIndex = 6721;
            this.TxtAck.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // TxtPend
            // 
            this.TxtPend.BackColor = System.Drawing.Color.Red;
            this.TxtPend.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPend.Font = new System.Drawing.Font("Times New Roman", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPend.Location = new System.Drawing.Point(368, 86);
            this.TxtPend.Multiline = true;
            this.TxtPend.Name = "TxtPend";
            this.TxtPend.Size = new System.Drawing.Size(62, 28);
            this.TxtPend.TabIndex = 6720;
            this.TxtPend.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // TxtTotal
            // 
            this.TxtTotal.BackColor = System.Drawing.Color.Aqua;
            this.TxtTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotal.Font = new System.Drawing.Font("Times New Roman", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotal.Location = new System.Drawing.Point(169, 86);
            this.TxtTotal.Multiline = true;
            this.TxtTotal.Name = "TxtTotal";
            this.TxtTotal.Size = new System.Drawing.Size(58, 28);
            this.TxtTotal.TabIndex = 6719;
            this.TxtTotal.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // FrmBreakDownReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1305, 564);
            this.Controls.Add(this.txtmachineName);
            this.Controls.Add(this.txtmachineId);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.cmbtype);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.dtTo);
            this.Controls.Add(this.dtfrom);
            this.Controls.Add(this.txttodt);
            this.Controls.Add(this.txtfromdt);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.groupBox1);
            this.Name = "FrmBreakDownReport";
            this.Text = "Break Down Summary";
            this.Load += new System.EventHandler(this.FrmBreakDownReport_Load);
            this.GrpReport.ResumeLayout(false);
            this.GrpReport.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGrnSumm)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private System.Windows.Forms.TextBox TxtAccountYear;
        public System.Windows.Forms.TextBox TxtPONo;
        public System.Windows.Forms.Label LblPoNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.DateTimePicker dtTo;
        private System.Windows.Forms.DateTimePicker dtfrom;
        public System.Windows.Forms.TextBox txttodt;
        private System.Windows.Forms.TextBox txtfromdt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox cmbtype;
        private System.Windows.Forms.TextBox TxtSuppCode;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox txtmachineId;
        private System.Windows.Forms.TextBox txtmachineName;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox txtEntryNo;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox txtpriority;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txtProblem;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label12;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdGrnSumm;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.Label label15;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtCompleted;
        private System.Windows.Forms.TextBox TxtAck;
        private System.Windows.Forms.TextBox TxtPend;
        private System.Windows.Forms.TextBox TxtTotal;

    }
}