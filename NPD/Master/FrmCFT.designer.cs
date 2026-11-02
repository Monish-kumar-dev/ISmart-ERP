namespace SWOT_MFG
{
    partial class FrmCFT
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCFT));
            this.TbCtrlAPQP = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label16 = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.TxtApproved = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtPrepared = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.FlexGrdACFT = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.GrdCustCFT = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label1 = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtAAccYear = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.LblCustName = new System.Windows.Forms.Label();
            this.TxtACustomerName = new System.Windows.Forms.TextBox();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtACustomerCode = new System.Windows.Forms.TextBox();
            this.TxtAPartName = new System.Windows.Forms.TextBox();
            this.TxtAPartNo = new System.Windows.Forms.TextBox();
            this.label39 = new System.Windows.Forms.Label();
            this.label40 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.TxtALocationName = new System.Windows.Forms.TextBox();
            this.label31 = new System.Windows.Forms.Label();
            this.label41 = new System.Windows.Forms.Label();
            this.TxtALocationCode = new System.Windows.Forms.TextBox();
            this.TxtAEntryNo = new System.Windows.Forms.TextBox();
            this.TxtAEntryDate = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label17 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtSEntryNo = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.DTPToDt = new System.Windows.Forms.DateTimePicker();
            this.DTPFromDt = new System.Windows.Forms.DateTimePicker();
            this.TxtToDt = new System.Windows.Forms.TextBox();
            this.TxtFromDt = new System.Windows.Forms.TextBox();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.FlexGrdECFT = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblECustomerHelp = new System.Windows.Forms.Label();
            this.LblPartHelp = new System.Windows.Forms.Label();
            this.TxtECustomerName = new System.Windows.Forms.TextBox();
            this.LblECustomer = new System.Windows.Forms.Label();
            this.TxtECustomerCode = new System.Windows.Forms.TextBox();
            this.TxtEPartName = new System.Windows.Forms.TextBox();
            this.LblEPart = new System.Windows.Forms.Label();
            this.TxtEPartNo = new System.Windows.Forms.TextBox();
            this.TxtELocationName = new System.Windows.Forms.TextBox();
            this.LblELocation = new System.Windows.Forms.Label();
            this.TxtELocation = new System.Windows.Forms.TextBox();
            this.LblELocationHelp = new System.Windows.Forms.Label();
            this.TbCtrlAPQP.SuspendLayout();
            this.Add.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.tabControl1.SuspendLayout();
            this.tabPage1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdACFT)).BeginInit();
            this.tabPage2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustCFT)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdECFT)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlAPQP
            // 
            this.TbCtrlAPQP.Controls.Add(this.Add);
            this.TbCtrlAPQP.Controls.Add(this.Edit);
            this.TbCtrlAPQP.Location = new System.Drawing.Point(-2, 0);
            this.TbCtrlAPQP.Name = "TbCtrlAPQP";
            this.TbCtrlAPQP.SelectedIndex = 0;
            this.TbCtrlAPQP.Size = new System.Drawing.Size(1115, 508);
            this.TbCtrlAPQP.TabIndex = 0;
            this.TbCtrlAPQP.SelectedIndexChanged += new System.EventHandler(this.TbCtrlCFT_SelectedIndexChanged);
            this.TbCtrlAPQP.Selecting += new System.Windows.Forms.TabControlCancelEventHandler(this.TbCtrlAPQP_Selecting);
            this.TbCtrlAPQP.Click += new System.EventHandler(this.TbCtrlCFT_Click);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.groupBox1);
            this.Add.Controls.Add(this.groupBox2);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1107, 482);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label16);
            this.groupBox1.Controls.Add(this.label15);
            this.groupBox1.Controls.Add(this.label14);
            this.groupBox1.Controls.Add(this.TxtApproved);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.TxtPrepared);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.tabControl1);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblDate);
            this.groupBox1.Controls.Add(this.TxtAAccYear);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.LblCustName);
            this.groupBox1.Controls.Add(this.TxtACustomerName);
            this.groupBox1.Controls.Add(this.LblCustCode);
            this.groupBox1.Controls.Add(this.TxtACustomerCode);
            this.groupBox1.Controls.Add(this.TxtAPartName);
            this.groupBox1.Controls.Add(this.TxtAPartNo);
            this.groupBox1.Controls.Add(this.label39);
            this.groupBox1.Controls.Add(this.label40);
            this.groupBox1.Controls.Add(this.LblHelp);
            this.groupBox1.Controls.Add(this.TxtALocationName);
            this.groupBox1.Controls.Add(this.label31);
            this.groupBox1.Controls.Add(this.label41);
            this.groupBox1.Controls.Add(this.TxtALocationCode);
            this.groupBox1.Controls.Add(this.TxtAEntryNo);
            this.groupBox1.Controls.Add(this.TxtAEntryDate);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Location = new System.Drawing.Point(6, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1095, 414);
            this.groupBox1.TabIndex = 7;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.ForeColor = System.Drawing.Color.Blue;
            this.label16.Location = new System.Drawing.Point(983, 379);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(51, 14);
            this.label16.TabIndex = 19728;
            this.label16.Text = "Press F1";
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label15.ForeColor = System.Drawing.Color.Blue;
            this.label15.Location = new System.Drawing.Point(282, 73);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(51, 14);
            this.label15.TabIndex = 19727;
            this.label15.Text = "Press F1";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label14.ForeColor = System.Drawing.Color.Blue;
            this.label14.Location = new System.Drawing.Point(961, 373);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(13, 15);
            this.label14.TabIndex = 19726;
            this.label14.Text = "*";
            // 
            // TxtApproved
            // 
            this.TxtApproved.BackColor = System.Drawing.Color.White;
            this.TxtApproved.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtApproved.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtApproved.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtApproved.Location = new System.Drawing.Point(806, 377);
            this.TxtApproved.Margin = new System.Windows.Forms.Padding(4);
            this.TxtApproved.Name = "TxtApproved";
            this.TxtApproved.ReadOnly = true;
            this.TxtApproved.Size = new System.Drawing.Size(148, 21);
            this.TxtApproved.TabIndex = 19725;
            this.TxtApproved.TabStop = false;
            this.TxtApproved.Tag = "S ApprovedBy";
            this.TxtApproved.DoubleClick += new System.EventHandler(this.TxtApproved_DoubleClick);
            this.TxtApproved.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtApproved_KeyDown);
            this.TxtApproved.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtApproved_KeyPress);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Black;
            this.label13.Location = new System.Drawing.Point(720, 379);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(80, 15);
            this.label13.TabIndex = 19724;
            this.label13.Text = "Approved By :";
            // 
            // TxtPrepared
            // 
            this.TxtPrepared.BackColor = System.Drawing.Color.LightGray;
            this.TxtPrepared.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPrepared.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPrepared.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPrepared.Location = new System.Drawing.Point(106, 377);
            this.TxtPrepared.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPrepared.Name = "TxtPrepared";
            this.TxtPrepared.ReadOnly = true;
            this.TxtPrepared.Size = new System.Drawing.Size(148, 21);
            this.TxtPrepared.TabIndex = 19723;
            this.TxtPrepared.TabStop = false;
            this.TxtPrepared.Tag = "S PreparedBy";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Black;
            this.label12.Location = new System.Drawing.Point(22, 379);
            this.label12.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(80, 15);
            this.label12.TabIndex = 19722;
            this.label12.Text = "Prepared By :";
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Location = new System.Drawing.Point(4, 124);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(1085, 246);
            this.tabControl1.TabIndex = 19721;
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage1.Controls.Add(this.FlexGrdACFT);
            this.tabPage1.Location = new System.Drawing.Point(4, 22);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(1077, 220);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Internal";
            // 
            // FlexGrdACFT
            // 
            this.FlexGrdACFT.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexGrdACFT.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGrdACFT.ColumnInfo = resources.GetString("FlexGrdACFT.ColumnInfo");
            this.FlexGrdACFT.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGrdACFT.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexGrdACFT.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdACFT.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdACFT.Location = new System.Drawing.Point(6, 6);
            this.FlexGrdACFT.Name = "FlexGrdACFT";
            this.FlexGrdACFT.Rows.Count = 2;
            this.FlexGrdACFT.Rows.DefaultSize = 20;
            this.FlexGrdACFT.Rows.MaxSize = 40;
            this.FlexGrdACFT.Rows.MinSize = 20;
            this.FlexGrdACFT.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlexGrdACFT.ShowCursor = true;
            this.FlexGrdACFT.Size = new System.Drawing.Size(1065, 208);
            this.FlexGrdACFT.StyleInfo = resources.GetString("FlexGrdACFT.StyleInfo");
            this.FlexGrdACFT.TabIndex = 19719;
            this.FlexGrdACFT.Tag = "SSSSO";
            this.FlexGrdACFT.DoubleClick += new System.EventHandler(this.FlexGrdACFT_DoubleClick);
            this.FlexGrdACFT.KeyDown += new System.Windows.Forms.KeyEventHandler(this.FlexGrdACFT_KeyDown);
            this.FlexGrdACFT.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FlexGrdACFT_KeyPress);
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage2.Controls.Add(this.GrdCustCFT);
            this.tabPage2.Location = new System.Drawing.Point(4, 22);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(1077, 220);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Customer";
            // 
            // GrdCustCFT
            // 
            this.GrdCustCFT.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdCustCFT.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdCustCFT.ColumnInfo = resources.GetString("GrdCustCFT.ColumnInfo");
            this.GrdCustCFT.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCustCFT.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdCustCFT.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdCustCFT.Location = new System.Drawing.Point(6, 6);
            this.GrdCustCFT.Name = "GrdCustCFT";
            this.GrdCustCFT.Rows.Count = 2;
            this.GrdCustCFT.Rows.DefaultSize = 20;
            this.GrdCustCFT.Size = new System.Drawing.Size(1065, 208);
            this.GrdCustCFT.StyleInfo = resources.GetString("GrdCustCFT.StyleInfo");
            this.GrdCustCFT.TabIndex = 36;
            this.GrdCustCFT.LeaveCell += new System.EventHandler(this.GrdCustCFT_LeaveCell);
            this.GrdCustCFT.Enter += new System.EventHandler(this.GrdCustCFT_Enter);
            this.GrdCustCFT.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdCustCFT_KeyDown);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(429, 17);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(13, 15);
            this.label1.TabIndex = 19720;
            this.label1.Text = "*";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(918, 46);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(85, 14);
            this.LblDate.TabIndex = 19717;
            this.LblDate.Text = "(DD/MM/YYYY)";
            this.LblDate.Visible = false;
            // 
            // TxtAAccYear
            // 
            this.TxtAAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAAccYear.Enabled = false;
            this.TxtAAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAAccYear.Location = new System.Drawing.Point(162, 42);
            this.TxtAAccYear.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAAccYear.Name = "TxtAAccYear";
            this.TxtAAccYear.ReadOnly = true;
            this.TxtAAccYear.Size = new System.Drawing.Size(92, 21);
            this.TxtAAccYear.TabIndex = 4;
            this.TxtAAccYear.TabStop = false;
            this.TxtAAccYear.Tag = "S Account Year";
            this.TxtAAccYear.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAAccYear_KeyDown);
            this.TxtAAccYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAAccYear_KeyPress);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(1072, 99);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(13, 15);
            this.label6.TabIndex = 19715;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(1072, 76);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(13, 15);
            this.label5.TabIndex = 19714;
            this.label5.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(263, 98);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(13, 15);
            this.label4.TabIndex = 19713;
            this.label4.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(263, 71);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(13, 15);
            this.label2.TabIndex = 19712;
            this.label2.Text = "*";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(262, 45);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(13, 15);
            this.label11.TabIndex = 19711;
            this.label11.Text = "*";
            // 
            // LblCustName
            // 
            this.LblCustName.AutoSize = true;
            this.LblCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustName.ForeColor = System.Drawing.Color.Black;
            this.LblCustName.Location = new System.Drawing.Point(697, 99);
            this.LblCustName.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCustName.Name = "LblCustName";
            this.LblCustName.Size = new System.Drawing.Size(103, 15);
            this.LblCustName.TabIndex = 19708;
            this.LblCustName.Text = "Customer Name :";
            // 
            // TxtACustomerName
            // 
            this.TxtACustomerName.BackColor = System.Drawing.Color.White;
            this.TxtACustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtACustomerName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtACustomerName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtACustomerName.Location = new System.Drawing.Point(806, 97);
            this.TxtACustomerName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtACustomerName.Name = "TxtACustomerName";
            this.TxtACustomerName.ReadOnly = true;
            this.TxtACustomerName.Size = new System.Drawing.Size(257, 21);
            this.TxtACustomerName.TabIndex = 9;
            this.TxtACustomerName.TabStop = false;
            this.TxtACustomerName.Tag = "S Customer Name";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.Color.Black;
            this.LblCustCode.Location = new System.Drawing.Point(4, 96);
            this.LblCustCode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.Size = new System.Drawing.Size(98, 15);
            this.LblCustCode.TabIndex = 19707;
            this.LblCustCode.Text = "Customer Code :";
            // 
            // TxtACustomerCode
            // 
            this.TxtACustomerCode.BackColor = System.Drawing.Color.White;
            this.TxtACustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtACustomerCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtACustomerCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtACustomerCode.Location = new System.Drawing.Point(106, 96);
            this.TxtACustomerCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtACustomerCode.Name = "TxtACustomerCode";
            this.TxtACustomerCode.ReadOnly = true;
            this.TxtACustomerCode.Size = new System.Drawing.Size(148, 21);
            this.TxtACustomerCode.TabIndex = 8;
            this.TxtACustomerCode.TabStop = false;
            this.TxtACustomerCode.Tag = "S Customer Code";
            this.TxtACustomerCode.DoubleClick += new System.EventHandler(this.TxtACustomerCode_DoubleClick);
            this.TxtACustomerCode.Enter += new System.EventHandler(this.TxtACustomerCode_Enter);
            this.TxtACustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtACustomerCode_KeyDown);
            this.TxtACustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtACustomerCode_KeyPress);
            this.TxtACustomerCode.Leave += new System.EventHandler(this.TxtACustomerCode_Leave);
            // 
            // TxtAPartName
            // 
            this.TxtAPartName.BackColor = System.Drawing.Color.White;
            this.TxtAPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAPartName.Location = new System.Drawing.Point(806, 72);
            this.TxtAPartName.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAPartName.Name = "TxtAPartName";
            this.TxtAPartName.ReadOnly = true;
            this.TxtAPartName.Size = new System.Drawing.Size(258, 21);
            this.TxtAPartName.TabIndex = 7;
            this.TxtAPartName.TabStop = false;
            this.TxtAPartName.Tag = "S Part Name";
            // 
            // TxtAPartNo
            // 
            this.TxtAPartNo.BackColor = System.Drawing.Color.White;
            this.TxtAPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAPartNo.Location = new System.Drawing.Point(106, 70);
            this.TxtAPartNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAPartNo.Name = "TxtAPartNo";
            this.TxtAPartNo.ReadOnly = true;
            this.TxtAPartNo.Size = new System.Drawing.Size(148, 21);
            this.TxtAPartNo.TabIndex = 6;
            this.TxtAPartNo.Tag = "S Part No";
            this.TxtAPartNo.DoubleClick += new System.EventHandler(this.TxtAPartNo_DoubleClick);
            this.TxtAPartNo.Enter += new System.EventHandler(this.TxtAPartNo_Enter);
            this.TxtAPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAPartNo_KeyDown);
            this.TxtAPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAPartNo_KeyPress);
            this.TxtAPartNo.Leave += new System.EventHandler(this.TxtAPartNo_Leave);
            // 
            // label39
            // 
            this.label39.AutoSize = true;
            this.label39.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label39.ForeColor = System.Drawing.Color.Black;
            this.label39.Location = new System.Drawing.Point(728, 75);
            this.label39.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label39.Name = "label39";
            this.label39.Size = new System.Drawing.Size(72, 15);
            this.label39.TabIndex = 19704;
            this.label39.Text = "Part Name :";
            // 
            // label40
            // 
            this.label40.AutoSize = true;
            this.label40.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label40.ForeColor = System.Drawing.Color.Black;
            this.label40.Location = new System.Drawing.Point(48, 70);
            this.label40.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label40.Name = "label40";
            this.label40.Size = new System.Drawing.Size(54, 15);
            this.label40.TabIndex = 19703;
            this.label40.Text = "Part No :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(448, 21);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(51, 14);
            this.LblHelp.TabIndex = 126;
            this.LblHelp.Text = "Press F1";
            this.LblHelp.Visible = false;
            // 
            // TxtALocationName
            // 
            this.TxtALocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtALocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtALocationName.Enabled = false;
            this.TxtALocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtALocationName.Location = new System.Drawing.Point(208, 17);
            this.TxtALocationName.Name = "TxtALocationName";
            this.TxtALocationName.ReadOnly = true;
            this.TxtALocationName.Size = new System.Drawing.Size(215, 21);
            this.TxtALocationName.TabIndex = 2;
            this.TxtALocationName.TabStop = false;
            this.TxtALocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtALocationName_KeyDown);
            this.TxtALocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtALocationName_KeyPress);
            // 
            // label31
            // 
            this.label31.AutoSize = true;
            this.label31.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label31.Location = new System.Drawing.Point(10, 19);
            this.label31.Name = "label31";
            this.label31.Size = new System.Drawing.Size(92, 15);
            this.label31.TabIndex = 19700;
            this.label31.Text = "Location Code :";
            // 
            // label41
            // 
            this.label41.AutoSize = true;
            this.label41.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label41.ForeColor = System.Drawing.Color.Black;
            this.label41.Location = new System.Drawing.Point(731, 47);
            this.label41.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label41.Name = "label41";
            this.label41.Size = new System.Drawing.Size(69, 15);
            this.label41.TabIndex = 19697;
            this.label41.Text = "Entry Date :";
            // 
            // TxtALocationCode
            // 
            this.TxtALocationCode.BackColor = System.Drawing.Color.White;
            this.TxtALocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtALocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtALocationCode.Location = new System.Drawing.Point(106, 17);
            this.TxtALocationCode.Name = "TxtALocationCode";
            this.TxtALocationCode.ReadOnly = true;
            this.TxtALocationCode.Size = new System.Drawing.Size(105, 21);
            this.TxtALocationCode.TabIndex = 1;
            this.TxtALocationCode.Tag = "S Location";
            this.TxtALocationCode.TextChanged += new System.EventHandler(this.TxtALocationCode_TextChanged);
            this.TxtALocationCode.DoubleClick += new System.EventHandler(this.TxtALocationCode_DoubleClick);
            this.TxtALocationCode.Enter += new System.EventHandler(this.TxtALocationCode_Enter);
            this.TxtALocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtALocationCode_KeyDown);
            this.TxtALocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtALocationCode_KeyPress);
            this.TxtALocationCode.Leave += new System.EventHandler(this.TxtALocationCode_Leave);
            // 
            // TxtAEntryNo
            // 
            this.TxtAEntryNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtAEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAEntryNo.Enabled = false;
            this.TxtAEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAEntryNo.Location = new System.Drawing.Point(106, 42);
            this.TxtAEntryNo.Margin = new System.Windows.Forms.Padding(5, 4, 5, 4);
            this.TxtAEntryNo.Name = "TxtAEntryNo";
            this.TxtAEntryNo.ReadOnly = true;
            this.TxtAEntryNo.Size = new System.Drawing.Size(56, 21);
            this.TxtAEntryNo.TabIndex = 3;
            this.TxtAEntryNo.TabStop = false;
            this.TxtAEntryNo.Tag = "S Entry No";
            // 
            // TxtAEntryDate
            // 
            this.TxtAEntryDate.AcceptsReturn = true;
            this.TxtAEntryDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtAEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAEntryDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAEntryDate.Enabled = false;
            this.TxtAEntryDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAEntryDate.ForeColor = System.Drawing.Color.Black;
            this.TxtAEntryDate.Location = new System.Drawing.Point(806, 45);
            this.TxtAEntryDate.MaxLength = 10;
            this.TxtAEntryDate.Name = "TxtAEntryDate";
            this.TxtAEntryDate.ReadOnly = true;
            this.TxtAEntryDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAEntryDate.Size = new System.Drawing.Size(106, 21);
            this.TxtAEntryDate.TabIndex = 5;
            this.TxtAEntryDate.TabStop = false;
            this.TxtAEntryDate.Tag = "D Entry Date";
            this.TxtAEntryDate.Enter += new System.EventHandler(this.TxtAEntryDate_Enter);
            this.TxtAEntryDate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAEntryDate_KeyDown);
            this.TxtAEntryDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAEntryDate_KeyPress);
            this.TxtAEntryDate.Leave += new System.EventHandler(this.TxtAEntryDate_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(43, 42);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 19698;
            this.label3.Text = "Entry No :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label17);
            this.groupBox2.Controls.Add(this.BtnCancel);
            this.groupBox2.Controls.Add(this.BtnSubmit);
            this.groupBox2.Location = new System.Drawing.Point(6, 422);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1093, 51);
            this.groupBox2.TabIndex = 16;
            this.groupBox2.TabStop = false;
            this.groupBox2.Enter += new System.EventHandler(this.groupBox2_Enter);
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label17.ForeColor = System.Drawing.Color.Blue;
            this.label17.Location = new System.Drawing.Point(983, 24);
            this.label17.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(102, 15);
            this.label17.TabIndex = 19738;
            this.label17.Text = "* Madatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(552, 16);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 15;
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
            this.BtnSubmit.Location = new System.Drawing.Point(469, 16);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 2, 4, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 14;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.label10);
            this.Edit.Controls.Add(this.TxtSEntryNo);
            this.Edit.Controls.Add(this.label9);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.label7);
            this.Edit.Controls.Add(this.DTPToDt);
            this.Edit.Controls.Add(this.DTPFromDt);
            this.Edit.Controls.Add(this.TxtToDt);
            this.Edit.Controls.Add(this.TxtFromDt);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShow);
            this.Edit.Controls.Add(this.FlexGrdECFT);
            this.Edit.Controls.Add(this.LblECustomerHelp);
            this.Edit.Controls.Add(this.LblPartHelp);
            this.Edit.Controls.Add(this.TxtECustomerName);
            this.Edit.Controls.Add(this.LblECustomer);
            this.Edit.Controls.Add(this.TxtECustomerCode);
            this.Edit.Controls.Add(this.TxtEPartName);
            this.Edit.Controls.Add(this.LblEPart);
            this.Edit.Controls.Add(this.TxtEPartNo);
            this.Edit.Controls.Add(this.TxtELocationName);
            this.Edit.Controls.Add(this.LblELocation);
            this.Edit.Controls.Add(this.TxtELocation);
            this.Edit.Controls.Add(this.LblELocationHelp);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1107, 482);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.Click += new System.EventHandler(this.Edit_Click);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(229, 74);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(54, 14);
            this.label10.TabIndex = 19739;
            this.label10.Text = "Press F1 ";
            // 
            // TxtSEntryNo
            // 
            this.TxtSEntryNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntryNo.Location = new System.Drawing.Point(69, 71);
            this.TxtSEntryNo.Name = "TxtSEntryNo";
            this.TxtSEntryNo.ReadOnly = true;
            this.TxtSEntryNo.Size = new System.Drawing.Size(154, 21);
            this.TxtSEntryNo.TabIndex = 19738;
            this.TxtSEntryNo.Tag = "";
            this.TxtSEntryNo.DoubleClick += new System.EventHandler(this.TxtSEntryNo_DoubleClick);
            this.TxtSEntryNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntryNo_KeyDown);
            this.TxtSEntryNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntryNo_KeyPress);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(7, 73);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(59, 15);
            this.label9.TabIndex = 19737;
            this.label9.Text = "Entry No :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(595, 49);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(24, 15);
            this.label8.TabIndex = 19736;
            this.label8.Text = "To ";
            this.label8.Visible = false;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(414, 53);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(71, 15);
            this.label7.TabIndex = 19735;
            this.label7.Text = "From Date :";
            this.label7.Visible = false;
            // 
            // DTPToDt
            // 
            this.DTPToDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPToDt.Location = new System.Drawing.Point(698, 48);
            this.DTPToDt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTPToDt.Name = "DTPToDt";
            this.DTPToDt.Size = new System.Drawing.Size(18, 21);
            this.DTPToDt.TabIndex = 19733;
            this.DTPToDt.TabStop = false;
            this.DTPToDt.Visible = false;
            // 
            // DTPFromDt
            // 
            this.DTPFromDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPFromDt.Location = new System.Drawing.Point(557, 50);
            this.DTPFromDt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTPFromDt.Name = "DTPFromDt";
            this.DTPFromDt.Size = new System.Drawing.Size(19, 21);
            this.DTPFromDt.TabIndex = 19734;
            this.DTPFromDt.Visible = false;
            // 
            // TxtToDt
            // 
            this.TxtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDt.Location = new System.Drawing.Point(626, 48);
            this.TxtToDt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtToDt.Multiline = true;
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.Size = new System.Drawing.Size(91, 23);
            this.TxtToDt.TabIndex = 19731;
            this.TxtToDt.Visible = false;
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDt.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDt.Location = new System.Drawing.Point(486, 50);
            this.TxtFromDt.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFromDt.Multiline = true;
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.Size = new System.Drawing.Size(91, 22);
            this.TxtFromDt.TabIndex = 19732;
            this.TxtFromDt.Visible = false;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(1024, 101);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 30);
            this.button1.TabIndex = 19730;
            this.button1.Text = "C&lear";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click_1);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(943, 101);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 19728;
            this.BtnGet.Text = "&Filter";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click_1);
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(862, 101);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(75, 30);
            this.BtnShow.TabIndex = 19729;
            this.BtnShow.Text = "&All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click_1);
            // 
            // FlexGrdECFT
            // 
            this.FlexGrdECFT.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.Both;
            this.FlexGrdECFT.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexGrdECFT.ColumnInfo = resources.GetString("FlexGrdECFT.ColumnInfo");
            this.FlexGrdECFT.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexGrdECFT.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlexGrdECFT.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdECFT.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexGrdECFT.Location = new System.Drawing.Point(10, 137);
            this.FlexGrdECFT.Name = "FlexGrdECFT";
            this.FlexGrdECFT.Rows.Count = 2;
            this.FlexGrdECFT.Rows.DefaultSize = 20;
            this.FlexGrdECFT.Rows.MaxSize = 40;
            this.FlexGrdECFT.Rows.MinSize = 20;
            this.FlexGrdECFT.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.FlexGrdECFT.ShowCursor = true;
            this.FlexGrdECFT.Size = new System.Drawing.Size(1089, 336);
            this.FlexGrdECFT.StyleInfo = resources.GetString("FlexGrdECFT.StyleInfo");
            this.FlexGrdECFT.TabIndex = 19722;
            this.FlexGrdECFT.Tag = "";
            this.FlexGrdECFT.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexGrdECFT_MouseClick);
            // 
            // LblECustomerHelp
            // 
            this.LblECustomerHelp.AutoSize = true;
            this.LblECustomerHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblECustomerHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblECustomerHelp.Location = new System.Drawing.Point(746, 19);
            this.LblECustomerHelp.Name = "LblECustomerHelp";
            this.LblECustomerHelp.Size = new System.Drawing.Size(51, 14);
            this.LblECustomerHelp.TabIndex = 19712;
            this.LblECustomerHelp.Text = "Press F1";
            // 
            // LblPartHelp
            // 
            this.LblPartHelp.AutoSize = true;
            this.LblPartHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblPartHelp.Location = new System.Drawing.Point(359, 48);
            this.LblPartHelp.Name = "LblPartHelp";
            this.LblPartHelp.Size = new System.Drawing.Size(54, 14);
            this.LblPartHelp.TabIndex = 19711;
            this.LblPartHelp.Text = "Press F1 ";
            // 
            // TxtECustomerName
            // 
            this.TxtECustomerName.BackColor = System.Drawing.Color.LightGray;
            this.TxtECustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtECustomerName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtECustomerName.Location = new System.Drawing.Point(572, 16);
            this.TxtECustomerName.Name = "TxtECustomerName";
            this.TxtECustomerName.ReadOnly = true;
            this.TxtECustomerName.Size = new System.Drawing.Size(168, 21);
            this.TxtECustomerName.TabIndex = 6;
            this.TxtECustomerName.Tag = "";
            // 
            // LblECustomer
            // 
            this.LblECustomer.AutoSize = true;
            this.LblECustomer.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblECustomer.Location = new System.Drawing.Point(418, 18);
            this.LblECustomer.Name = "LblECustomer";
            this.LblECustomer.Size = new System.Drawing.Size(66, 15);
            this.LblECustomer.TabIndex = 66;
            this.LblECustomer.Text = "Customer :";
            // 
            // TxtECustomerCode
            // 
            this.TxtECustomerCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtECustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtECustomerCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtECustomerCode.Location = new System.Drawing.Point(486, 16);
            this.TxtECustomerCode.Name = "TxtECustomerCode";
            this.TxtECustomerCode.ReadOnly = true;
            this.TxtECustomerCode.Size = new System.Drawing.Size(87, 21);
            this.TxtECustomerCode.TabIndex = 5;
            this.TxtECustomerCode.Tag = "";
            this.TxtECustomerCode.DoubleClick += new System.EventHandler(this.TxtECustomerCode_DoubleClick);
            this.TxtECustomerCode.Enter += new System.EventHandler(this.TxtECustomerCode_Enter);
            this.TxtECustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtECustomerCode_KeyDown);
            this.TxtECustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtECustomerCode_KeyPress);
            this.TxtECustomerCode.Leave += new System.EventHandler(this.TxtECustomerCode_Leave);
            // 
            // TxtEPartName
            // 
            this.TxtEPartName.BackColor = System.Drawing.Color.LightGray;
            this.TxtEPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEPartName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEPartName.Location = new System.Drawing.Point(178, 44);
            this.TxtEPartName.Name = "TxtEPartName";
            this.TxtEPartName.Size = new System.Drawing.Size(176, 21);
            this.TxtEPartName.TabIndex = 4;
            this.TxtEPartName.Tag = "";
            // 
            // LblEPart
            // 
            this.LblEPart.AutoSize = true;
            this.LblEPart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEPart.Location = new System.Drawing.Point(31, 44);
            this.LblEPart.Name = "LblEPart";
            this.LblEPart.Size = new System.Drawing.Size(35, 15);
            this.LblEPart.TabIndex = 65;
            this.LblEPart.Text = "Part :";
            // 
            // TxtEPartNo
            // 
            this.TxtEPartNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEPartNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEPartNo.Location = new System.Drawing.Point(69, 44);
            this.TxtEPartNo.Name = "TxtEPartNo";
            this.TxtEPartNo.ReadOnly = true;
            this.TxtEPartNo.Size = new System.Drawing.Size(110, 21);
            this.TxtEPartNo.TabIndex = 3;
            this.TxtEPartNo.Tag = "";
            this.TxtEPartNo.DoubleClick += new System.EventHandler(this.TxtEPartNo_DoubleClick);
            this.TxtEPartNo.Enter += new System.EventHandler(this.TxtEPartNo_Enter);
            this.TxtEPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEPartNo_KeyDown);
            this.TxtEPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEPartNo_KeyPress);
            this.TxtEPartNo.Leave += new System.EventHandler(this.TxtEPartNo_Leave);
            // 
            // TxtELocationName
            // 
            this.TxtELocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtELocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtELocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtELocationName.Location = new System.Drawing.Point(172, 17);
            this.TxtELocationName.MaxLength = 100;
            this.TxtELocationName.Name = "TxtELocationName";
            this.TxtELocationName.Size = new System.Drawing.Size(182, 21);
            this.TxtELocationName.TabIndex = 2;
            this.TxtELocationName.Tag = "";
            // 
            // LblELocation
            // 
            this.LblELocation.AutoSize = true;
            this.LblELocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblELocation.Location = new System.Drawing.Point(6, 19);
            this.LblELocation.Name = "LblELocation";
            this.LblELocation.Size = new System.Drawing.Size(60, 15);
            this.LblELocation.TabIndex = 62;
            this.LblELocation.Text = "Location :";
            // 
            // TxtELocation
            // 
            this.TxtELocation.BackColor = System.Drawing.SystemColors.Window;
            this.TxtELocation.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtELocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtELocation.Location = new System.Drawing.Point(69, 17);
            this.TxtELocation.MaxLength = 50;
            this.TxtELocation.Name = "TxtELocation";
            this.TxtELocation.ReadOnly = true;
            this.TxtELocation.Size = new System.Drawing.Size(104, 21);
            this.TxtELocation.TabIndex = 1;
            this.TxtELocation.Tag = "";
            this.TxtELocation.DoubleClick += new System.EventHandler(this.TxtELocation_DoubleClick);
            this.TxtELocation.Enter += new System.EventHandler(this.TxtELocation_Enter);
            this.TxtELocation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtELocation_KeyDown);
            this.TxtELocation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtELocation_KeyPress);
            this.TxtELocation.Leave += new System.EventHandler(this.TxtELocation_Leave);
            // 
            // LblELocationHelp
            // 
            this.LblELocationHelp.AutoSize = true;
            this.LblELocationHelp.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblELocationHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblELocationHelp.Location = new System.Drawing.Point(359, 20);
            this.LblELocationHelp.Name = "LblELocationHelp";
            this.LblELocationHelp.Size = new System.Drawing.Size(51, 14);
            this.LblELocationHelp.TabIndex = 63;
            this.LblELocationHelp.Text = "Press F1";
            // 
            // FrmCFT
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1113, 507);
            this.Controls.Add(this.TbCtrlAPQP);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmCFT";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "CFT";
            this.Activated += new System.EventHandler(this.FrmCFT_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmCFT_FormClosing);
            this.Load += new System.EventHandler(this.FrmCFT_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCFT_KeyPress);
            this.TbCtrlAPQP.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.tabControl1.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdACFT)).EndInit();
            this.tabPage2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustCFT)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexGrdECFT)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlAPQP;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.TextBox TxtECustomerName;
        private System.Windows.Forms.Label LblECustomer;
        private System.Windows.Forms.TextBox TxtECustomerCode;
        private System.Windows.Forms.TextBox TxtEPartName;
        private System.Windows.Forms.Label LblEPart;
        private System.Windows.Forms.TextBox TxtEPartNo;
        private System.Windows.Forms.TextBox TxtELocationName;
        private System.Windows.Forms.Label LblELocation;
        private System.Windows.Forms.TextBox TxtELocation;
        private System.Windows.Forms.Label LblELocationHelp;
        private System.Windows.Forms.TextBox TxtALocationName;
        private System.Windows.Forms.Label label31;
        private System.Windows.Forms.Label label41;
        private System.Windows.Forms.TextBox TxtALocationCode;
        private System.Windows.Forms.TextBox TxtAEntryNo;
        public System.Windows.Forms.TextBox TxtAEntryDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblCustName;
        private System.Windows.Forms.TextBox TxtACustomerName;
        private System.Windows.Forms.Label LblCustCode;
        private System.Windows.Forms.TextBox TxtACustomerCode;
        private System.Windows.Forms.TextBox TxtAPartName;
        private System.Windows.Forms.TextBox TxtAPartNo;
        private System.Windows.Forms.Label label39;
        private System.Windows.Forms.Label label40;
        private System.Windows.Forms.Label LblECustomerHelp;
        private System.Windows.Forms.Label LblPartHelp;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.TextBox TxtAAccYear;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGrdACFT;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexGrdECFT;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnGet;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.DateTimePicker DTPToDt;
        private System.Windows.Forms.DateTimePicker DTPFromDt;
        private System.Windows.Forms.TextBox TxtToDt;
        private System.Windows.Forms.TextBox TxtFromDt;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtSEntryNo;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCustCFT;
        private System.Windows.Forms.TextBox TxtApproved;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtPrepared;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Label label17;
        private System.Windows.Forms.Label label14;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.Label label15;

    }
}