namespace SWOT_MFG
{
    partial class FrmTentativeSch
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTentativeSch));
            this.TbCtrlTensch = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnItemSel = new System.Windows.Forms.Button();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtSchDate = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.TxtIncMat = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label31 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label11 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.SchYear = new System.Windows.Forms.TextBox();
            this.TxtScheduleNo = new System.Windows.Forms.TextBox();
            this.lbldate = new System.Windows.Forms.Label();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.lbls2 = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.lbls5 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.lbls3 = new System.Windows.Forms.Label();
            this.lbls4 = new System.Windows.Forms.Label();
            this.TxtRemarks = new System.Windows.Forms.TextBox();
            this.GrdTenSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label6 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.InnerPnl = new System.Windows.Forms.Panel();
            this.GrpItemSelect = new System.Windows.Forms.GroupBox();
            this.ChkSelAll = new System.Windows.Forms.CheckBox();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtSelItem = new System.Windows.Forms.TextBox();
            this.BtnOk = new System.Windows.Forms.Button();
            this.GrdCustItem = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.label9 = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtSScheduleNo = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.CmbPageSize = new System.Windows.Forms.ComboBox();
            this.label22 = new System.Windows.Forms.Label();
            this.groupBox6 = new System.Windows.Forms.GroupBox();
            this.Page = new System.Windows.Forms.Label();
            this.BtnPrevious = new System.Windows.Forms.Button();
            this.BtnFirst = new System.Windows.Forms.Button();
            this.BtnNext = new System.Windows.Forms.Button();
            this.BtnLast = new System.Windows.Forms.Button();
            this.BtnGo = new System.Windows.Forms.Button();
            this.TxtPageNo = new System.Windows.Forms.TextBox();
            this.lblPageDesc = new System.Windows.Forms.Label();
            this.BtnShow = new System.Windows.Forms.Button();
            this.TxtSPartNo = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.FlexEditSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TbCtrlTensch.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTenSch)).BeginInit();
            this.InnerPnl.SuspendLayout();
            this.GrpItemSelect.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustItem)).BeginInit();
            this.tabPage2.SuspendLayout();
            this.groupBox6.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexEditSch)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlTensch
            // 
            this.TbCtrlTensch.Controls.Add(this.tabPage1);
            this.TbCtrlTensch.Controls.Add(this.tabPage2);
            this.TbCtrlTensch.Dock = System.Windows.Forms.DockStyle.Fill;
            this.TbCtrlTensch.Location = new System.Drawing.Point(0, 0);
            this.TbCtrlTensch.Name = "TbCtrlTensch";
            this.TbCtrlTensch.SelectedIndex = 0;
            this.TbCtrlTensch.Size = new System.Drawing.Size(908, 509);
            this.TbCtrlTensch.TabIndex = 0;
            this.TbCtrlTensch.SelectedIndexChanged += new System.EventHandler(this.TbCtrlTensch_SelectedIndexChanged);
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.tabPage1.Controls.Add(this.groupBox1);
            this.tabPage1.Controls.Add(this.InnerPnl);
            this.tabPage1.Location = new System.Drawing.Point(4, 24);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(900, 481);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Add";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnItemSel);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.TxtSchDate);
            this.groupBox1.Controls.Add(this.label10);
            this.groupBox1.Controls.Add(this.TxtIncMat);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.label31);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label11);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.LblHelp1);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.CmbMonth);
            this.groupBox1.Controls.Add(this.TxtCustName);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.SchYear);
            this.groupBox1.Controls.Add(this.TxtScheduleNo);
            this.groupBox1.Controls.Add(this.lbldate);
            this.groupBox1.Controls.Add(this.TxtCustCode);
            this.groupBox1.Controls.Add(this.lbls2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.lbls5);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.lbls3);
            this.groupBox1.Controls.Add(this.lbls4);
            this.groupBox1.Controls.Add(this.TxtRemarks);
            this.groupBox1.Controls.Add(this.GrdTenSch);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(892, 473);
            this.groupBox1.TabIndex = 19698;
            this.groupBox1.TabStop = false;
            // 
            // BtnItemSel
            // 
            this.BtnItemSel.FlatAppearance.BorderColor = System.Drawing.Color.Green;
            this.BtnItemSel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnItemSel.Font = new System.Drawing.Font("Palatino Linotype", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnItemSel.ForeColor = System.Drawing.Color.Green;
            this.BtnItemSel.Location = new System.Drawing.Point(435, 75);
            this.BtnItemSel.Name = "BtnItemSel";
            this.BtnItemSel.Size = new System.Drawing.Size(79, 25);
            this.BtnItemSel.TabIndex = 19704;
            this.BtnItemSel.Text = "&List  items";
            this.BtnItemSel.UseVisualStyleBackColor = true;
            this.BtnItemSel.Click += new System.EventHandler(this.BtnItemSel_Click);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(706, 436);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(113, 15);
            this.label12.TabIndex = 19703;
            this.label12.Text = "* Mandatory Fields";
            // 
            // TxtSchDate
            // 
            this.TxtSchDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtSchDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSchDate.Enabled = false;
            this.TxtSchDate.Location = new System.Drawing.Point(697, 44);
            this.TxtSchDate.Name = "TxtSchDate";
            this.TxtSchDate.ReadOnly = true;
            this.TxtSchDate.Size = new System.Drawing.Size(107, 21);
            this.TxtSchDate.TabIndex = 6;
            // 
            // label10
            // 
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.Color.Blue;
            this.label10.Location = new System.Drawing.Point(138, 23);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(10, 10);
            this.label10.TabIndex = 19697;
            this.label10.Text = "*";
            // 
            // TxtIncMat
            // 
            this.TxtIncMat.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIncMat.Location = new System.Drawing.Point(226, 44);
            this.TxtIncMat.Name = "TxtIncMat";
            this.TxtIncMat.Size = new System.Drawing.Size(49, 21);
            this.TxtIncMat.TabIndex = 96;
            this.TxtIncMat.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(255, 18);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(288, 21);
            this.TxtLocationName.TabIndex = 19694;
            this.TxtLocationName.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(58, 44);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(84, 15);
            this.label1.TabIndex = 0;
            this.label1.Text = "Schedule No :";
            // 
            // label31
            // 
            this.label31.AutoSize = true;
            this.label31.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label31.Location = new System.Drawing.Point(82, 21);
            this.label31.Name = "label31";
            this.label31.Size = new System.Drawing.Size(60, 15);
            this.label31.TabIndex = 19696;
            this.label31.Text = "Location :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(44, 72);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(98, 15);
            this.label2.TabIndex = 1;
            this.label2.Text = "Customer Code :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(153, 18);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(103, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.TextChanged += new System.EventHandler(this.TxtLocationCode_TextChanged);
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(8, 95);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(134, 15);
            this.label3.TabIndex = 2;
            this.label3.Text = "Schedule Month & Year :";
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.ForeColor = System.Drawing.Color.Blue;
            this.label11.Location = new System.Drawing.Point(545, 21);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(58, 15);
            this.label11.TabIndex = 19695;
            this.label11.Text = "Press F1 ";
            this.label11.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(588, 44);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(94, 15);
            this.label4.TabIndex = 3;
            this.label4.Text = "Schedule Date :";
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(277, 72);
            this.LblHelp1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(53, 15);
            this.LblHelp1.TabIndex = 98;
            this.LblHelp1.Text = "Press F1";
            this.LblHelp1.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(579, 71);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(103, 15);
            this.label5.TabIndex = 4;
            this.label5.Text = "Customer Name :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.CmbMonth.Location = new System.Drawing.Point(152, 94);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(49, 23);
            this.CmbMonth.TabIndex = 3;
            this.CmbMonth.Tag = "S Schedule Month";
            // 
            // TxtCustName
            // 
            this.TxtCustName.BackColor = System.Drawing.Color.LightGray;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Enabled = false;
            this.TxtCustName.Location = new System.Drawing.Point(697, 69);
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.Size = new System.Drawing.Size(122, 21);
            this.TxtCustName.TabIndex = 7;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Location = new System.Drawing.Point(215, 44);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(60, 21);
            this.TxtAccYear.TabIndex = 8;
            this.TxtAccYear.Visible = false;
            // 
            // SchYear
            // 
            this.SchYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.SchYear.Location = new System.Drawing.Point(200, 94);
            this.SchYear.Multiline = true;
            this.SchYear.Name = "SchYear";
            this.SchYear.Size = new System.Drawing.Size(75, 23);
            this.SchYear.TabIndex = 4;
            this.SchYear.Tag = "S Schedule Year";
            this.SchYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.SchYear_KeyPress);
            this.SchYear.Validated += new System.EventHandler(this.SchYear_Validated);
            // 
            // TxtScheduleNo
            // 
            this.TxtScheduleNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtScheduleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtScheduleNo.Enabled = false;
            this.TxtScheduleNo.Location = new System.Drawing.Point(153, 44);
            this.TxtScheduleNo.Name = "TxtScheduleNo";
            this.TxtScheduleNo.ReadOnly = true;
            this.TxtScheduleNo.Size = new System.Drawing.Size(231, 21);
            this.TxtScheduleNo.TabIndex = 11;
            // 
            // lbldate
            // 
            this.lbldate.AutoSize = true;
            this.lbldate.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbldate.ForeColor = System.Drawing.Color.Blue;
            this.lbldate.Location = new System.Drawing.Point(807, 46);
            this.lbldate.Name = "lbldate";
            this.lbldate.Size = new System.Drawing.Size(83, 15);
            this.lbldate.TabIndex = 56;
            this.lbldate.Text = "(dd/mm/yyyy)";
            this.lbldate.Visible = false;
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Location = new System.Drawing.Point(152, 69);
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.Size = new System.Drawing.Size(123, 21);
            this.TxtCustCode.TabIndex = 2;
            this.TxtCustCode.Tag = "S Customer Code";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.Enter += new System.EventHandler(this.TxtCustCode_Enter);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            this.TxtCustCode.Leave += new System.EventHandler(this.TxtCustCode_Leave);
            // 
            // lbls2
            // 
            this.lbls2.AutoSize = true;
            this.lbls2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls2.ForeColor = System.Drawing.Color.Blue;
            this.lbls2.Location = new System.Drawing.Point(682, 47);
            this.lbls2.Name = "lbls2";
            this.lbls2.Size = new System.Drawing.Size(12, 15);
            this.lbls2.TabIndex = 55;
            this.lbls2.Text = "*";
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(787, 44);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 51;
            this.DTP1.Visible = false;
            // 
            // lbls5
            // 
            this.lbls5.AutoSize = true;
            this.lbls5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls5.ForeColor = System.Drawing.Color.Blue;
            this.lbls5.Location = new System.Drawing.Point(138, 98);
            this.lbls5.Name = "lbls5";
            this.lbls5.Size = new System.Drawing.Size(12, 15);
            this.lbls5.TabIndex = 54;
            this.lbls5.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(435, 436);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(79, 30);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // lbls3
            // 
            this.lbls3.AutoSize = true;
            this.lbls3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls3.ForeColor = System.Drawing.Color.Blue;
            this.lbls3.Location = new System.Drawing.Point(138, 47);
            this.lbls3.Name = "lbls3";
            this.lbls3.Size = new System.Drawing.Size(12, 15);
            this.lbls3.TabIndex = 52;
            this.lbls3.Text = "*";
            // 
            // lbls4
            // 
            this.lbls4.AutoSize = true;
            this.lbls4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls4.ForeColor = System.Drawing.Color.Blue;
            this.lbls4.Location = new System.Drawing.Point(138, 75);
            this.lbls4.Name = "lbls4";
            this.lbls4.Size = new System.Drawing.Size(12, 15);
            this.lbls4.TabIndex = 53;
            this.lbls4.Text = "*";
            // 
            // TxtRemarks
            // 
            this.TxtRemarks.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRemarks.Location = new System.Drawing.Point(200, 387);
            this.TxtRemarks.Multiline = true;
            this.TxtRemarks.Name = "TxtRemarks";
            this.TxtRemarks.Size = new System.Drawing.Size(365, 43);
            this.TxtRemarks.TabIndex = 6;
            // 
            // GrdTenSch
            // 
            this.GrdTenSch.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.GrdTenSch.ColumnInfo = resources.GetString("GrdTenSch.ColumnInfo");
            this.GrdTenSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdTenSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdTenSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdTenSch.Location = new System.Drawing.Point(11, 138);
            this.GrdTenSch.Name = "GrdTenSch";
            this.GrdTenSch.Rows.Count = 2;
            this.GrdTenSch.Rows.DefaultSize = 20;
            this.GrdTenSch.Size = new System.Drawing.Size(871, 242);
            this.GrdTenSch.StyleInfo = resources.GetString("GrdTenSch.StyleInfo");
            this.GrdTenSch.TabIndex = 5;
            this.GrdTenSch.Tag = "SOSNSOOO";
            this.GrdTenSch.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdTenSch_SetupEditor);
            this.GrdTenSch.Click += new System.EventHandler(this.GrdTenSch_Click);
            this.GrdTenSch.DoubleClick += new System.EventHandler(this.GrdTenSch_DoubleClick);
            this.GrdTenSch.Enter += new System.EventHandler(this.GrdTenSch_Enter);
            this.GrdTenSch.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTenSch_KeyDown);
            this.GrdTenSch.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdTenSch_KeyPress);
            this.GrdTenSch.Leave += new System.EventHandler(this.GrdTenSch_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(134, 406);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(63, 15);
            this.label6.TabIndex = 5;
            this.label6.Text = "Remarks :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(350, 436);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(79, 30);
            this.BtnSubmit.TabIndex = 7;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // InnerPnl
            // 
            this.InnerPnl.Controls.Add(this.GrpItemSelect);
            this.InnerPnl.Location = new System.Drawing.Point(6, 0);
            this.InnerPnl.Name = "InnerPnl";
            this.InnerPnl.Size = new System.Drawing.Size(887, 470);
            this.InnerPnl.TabIndex = 19704;
            // 
            // GrpItemSelect
            // 
            this.GrpItemSelect.Controls.Add(this.ChkSelAll);
            this.GrpItemSelect.Controls.Add(this.label13);
            this.GrpItemSelect.Controls.Add(this.TxtSelItem);
            this.GrpItemSelect.Controls.Add(this.BtnOk);
            this.GrpItemSelect.Controls.Add(this.GrdCustItem);
            this.GrpItemSelect.ForeColor = System.Drawing.Color.Green;
            this.GrpItemSelect.Location = new System.Drawing.Point(8, 6);
            this.GrpItemSelect.Name = "GrpItemSelect";
            this.GrpItemSelect.Size = new System.Drawing.Size(871, 448);
            this.GrpItemSelect.TabIndex = 0;
            this.GrpItemSelect.TabStop = false;
            this.GrpItemSelect.Text = "Select Item";
            // 
            // ChkSelAll
            // 
            this.ChkSelAll.AutoSize = true;
            this.ChkSelAll.ForeColor = System.Drawing.Color.Green;
            this.ChkSelAll.Location = new System.Drawing.Point(469, 28);
            this.ChkSelAll.Name = "ChkSelAll";
            this.ChkSelAll.Size = new System.Drawing.Size(76, 19);
            this.ChkSelAll.TabIndex = 282;
            this.ChkSelAll.Text = "Select All";
            this.ChkSelAll.UseVisualStyleBackColor = true;
            this.ChkSelAll.CheckedChanged += new System.EventHandler(this.ChkSelAll_CheckedChanged);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.ForeColor = System.Drawing.Color.Green;
            this.label13.Location = new System.Drawing.Point(232, 29);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(44, 15);
            this.label13.TabIndex = 281;
            this.label13.Text = "PoNo :";
            // 
            // TxtSelItem
            // 
            this.TxtSelItem.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSelItem.Location = new System.Drawing.Point(282, 26);
            this.TxtSelItem.Name = "TxtSelItem";
            this.TxtSelItem.Size = new System.Drawing.Size(166, 21);
            this.TxtSelItem.TabIndex = 280;
            this.TxtSelItem.TextChanged += new System.EventHandler(this.TxtSelItem_TextChanged);
            this.TxtSelItem.DoubleClick += new System.EventHandler(this.TxtSelItem_DoubleClick);
            this.TxtSelItem.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSelItem_KeyDown);
            this.TxtSelItem.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSelItem_KeyPress);
            this.TxtSelItem.Leave += new System.EventHandler(this.TxtSelItem_Leave);
            // 
            // BtnOk
            // 
            this.BtnOk.BackColor = System.Drawing.Color.White;
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(398, 402);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(74, 27);
            this.BtnOk.TabIndex = 279;
            this.BtnOk.Text = "&OK";
            this.BtnOk.UseVisualStyleBackColor = false;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // GrdCustItem
            // 
            this.GrdCustItem.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.GrdCustItem.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdCustItem.BackColor = System.Drawing.Color.GhostWhite;
            this.GrdCustItem.ColumnInfo = resources.GetString("GrdCustItem.ColumnInfo");
            this.GrdCustItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdCustItem.ForeColor = System.Drawing.Color.MidnightBlue;
            this.GrdCustItem.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.GrdCustItem.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdCustItem.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdCustItem.Location = new System.Drawing.Point(90, 62);
            this.GrdCustItem.Name = "GrdCustItem";
            this.GrdCustItem.Rows.DefaultSize = 19;
            this.GrdCustItem.Size = new System.Drawing.Size(691, 334);
            this.GrdCustItem.StyleInfo = resources.GetString("GrdCustItem.StyleInfo");
            this.GrdCustItem.TabIndex = 278;
            this.GrdCustItem.Tag = "OOSSOOOOOSNNOOOOOOOOOOO";
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.tabPage2.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.tabPage2.Controls.Add(this.textBox1);
            this.tabPage2.Controls.Add(this.DTP5);
            this.tabPage2.Controls.Add(this.label9);
            this.tabPage2.Controls.Add(this.DTP4);
            this.tabPage2.Controls.Add(this.TxtTo);
            this.tabPage2.Controls.Add(this.TxtFrom);
            this.tabPage2.Controls.Add(this.LblFrom);
            this.tabPage2.Controls.Add(this.TxtSScheduleNo);
            this.tabPage2.Controls.Add(this.label8);
            this.tabPage2.Controls.Add(this.button1);
            this.tabPage2.Controls.Add(this.CmbPageSize);
            this.tabPage2.Controls.Add(this.label22);
            this.tabPage2.Controls.Add(this.groupBox6);
            this.tabPage2.Controls.Add(this.BtnShow);
            this.tabPage2.Controls.Add(this.TxtSPartNo);
            this.tabPage2.Controls.Add(this.label7);
            this.tabPage2.Controls.Add(this.FlexEditSch);
            this.tabPage2.Location = new System.Drawing.Point(4, 24);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(900, 481);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Edit";
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(448, 399);
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(100, 21);
            this.textBox1.TabIndex = 6760;
            this.textBox1.Visible = false;
            this.textBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox1_KeyPress);
            this.textBox1.Validated += new System.EventHandler(this.textBox1_Validated);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(470, 47);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(19, 21);
            this.DTP5.TabIndex = 6759;
            this.DTP5.TabStop = false;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.Location = new System.Drawing.Point(335, 49);
            this.label9.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(27, 15);
            this.label9.TabIndex = 6758;
            this.label9.Text = "To :";
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(472, 12);
            this.DTP4.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(18, 21);
            this.DTP4.TabIndex = 6756;
            this.DTP4.TabStop = false;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(365, 47);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(124, 21);
            this.TxtTo.TabIndex = 6755;
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(365, 12);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(125, 21);
            this.TxtFrom.TabIndex = 6754;
            this.TxtFrom.LocationChanged += new System.EventHandler(this.TxtFrom_LocationChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(320, 12);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 6757;
            this.LblFrom.Text = "From :";
            // 
            // TxtSScheduleNo
            // 
            this.TxtSScheduleNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSScheduleNo.Location = new System.Drawing.Point(139, 12);
            this.TxtSScheduleNo.Name = "TxtSScheduleNo";
            this.TxtSScheduleNo.ReadOnly = true;
            this.TxtSScheduleNo.Size = new System.Drawing.Size(177, 21);
            this.TxtSScheduleNo.TabIndex = 6753;
            this.TxtSScheduleNo.DoubleClick += new System.EventHandler(this.TxtSScheduleNo_DoubleClick);
            this.TxtSScheduleNo.Enter += new System.EventHandler(this.TxtSScheduleNo_Enter);
            this.TxtSScheduleNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSScheduleNo_KeyDown);
            this.TxtSScheduleNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSScheduleNo_KeyPress);
            this.TxtSScheduleNo.Leave += new System.EventHandler(this.TxtSScheduleNo_Leave);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(5, 15);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(133, 15);
            this.label8.TabIndex = 6752;
            this.label8.Text = "Tentaive Schedule No :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(514, 22);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(79, 30);
            this.button1.TabIndex = 6751;
            this.button1.Text = "Get";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // CmbPageSize
            // 
            this.CmbPageSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPageSize.FormattingEnabled = true;
            this.CmbPageSize.Items.AddRange(new object[] {
            "10",
            "25",
            "50",
            "100"});
            this.CmbPageSize.Location = new System.Drawing.Point(781, 420);
            this.CmbPageSize.Name = "CmbPageSize";
            this.CmbPageSize.Size = new System.Drawing.Size(51, 23);
            this.CmbPageSize.TabIndex = 6749;
            this.CmbPageSize.SelectedIndexChanged += new System.EventHandler(this.CmbPageSize_SelectedIndexChanged);
            // 
            // label22
            // 
            this.label22.AutoSize = true;
            this.label22.Location = new System.Drawing.Point(711, 424);
            this.label22.Name = "label22";
            this.label22.Size = new System.Drawing.Size(69, 15);
            this.label22.TabIndex = 6750;
            this.label22.Text = "Page Size :";
            // 
            // groupBox6
            // 
            this.groupBox6.BackgroundImageLayout = System.Windows.Forms.ImageLayout.None;
            this.groupBox6.Controls.Add(this.Page);
            this.groupBox6.Controls.Add(this.BtnPrevious);
            this.groupBox6.Controls.Add(this.BtnFirst);
            this.groupBox6.Controls.Add(this.BtnNext);
            this.groupBox6.Controls.Add(this.BtnLast);
            this.groupBox6.Controls.Add(this.BtnGo);
            this.groupBox6.Controls.Add(this.TxtPageNo);
            this.groupBox6.Controls.Add(this.lblPageDesc);
            this.groupBox6.Location = new System.Drawing.Point(53, 402);
            this.groupBox6.Name = "groupBox6";
            this.groupBox6.Size = new System.Drawing.Size(608, 51);
            this.groupBox6.TabIndex = 6748;
            this.groupBox6.TabStop = false;
            // 
            // Page
            // 
            this.Page.AutoSize = true;
            this.Page.Location = new System.Drawing.Point(154, 21);
            this.Page.Name = "Page";
            this.Page.Size = new System.Drawing.Size(10, 15);
            this.Page.TabIndex = 17;
            this.Page.Text = "l";
            // 
            // BtnPrevious
            // 
            this.BtnPrevious.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrevious.Location = new System.Drawing.Point(5, 21);
            this.BtnPrevious.Name = "BtnPrevious";
            this.BtnPrevious.Size = new System.Drawing.Size(25, 21);
            this.BtnPrevious.TabIndex = 9;
            this.BtnPrevious.Text = "<<";
            this.BtnPrevious.UseVisualStyleBackColor = true;
            this.BtnPrevious.Click += new System.EventHandler(this.BtnPrevious_Click);
            // 
            // BtnFirst
            // 
            this.BtnFirst.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnFirst.Location = new System.Drawing.Point(32, 21);
            this.BtnFirst.Name = "BtnFirst";
            this.BtnFirst.Size = new System.Drawing.Size(25, 21);
            this.BtnFirst.TabIndex = 10;
            this.BtnFirst.Text = "<";
            this.BtnFirst.UseVisualStyleBackColor = true;
            this.BtnFirst.Click += new System.EventHandler(this.BtnFirst_Click);
            // 
            // BtnNext
            // 
            this.BtnNext.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnNext.Location = new System.Drawing.Point(62, 21);
            this.BtnNext.Name = "BtnNext";
            this.BtnNext.Size = new System.Drawing.Size(25, 21);
            this.BtnNext.TabIndex = 11;
            this.BtnNext.Text = ">";
            this.BtnNext.UseVisualStyleBackColor = true;
            this.BtnNext.Click += new System.EventHandler(this.BtnNext_Click);
            // 
            // BtnLast
            // 
            this.BtnLast.Font = new System.Drawing.Font("Microsoft Sans Serif", 6F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnLast.Location = new System.Drawing.Point(92, 21);
            this.BtnLast.Name = "BtnLast";
            this.BtnLast.Size = new System.Drawing.Size(25, 21);
            this.BtnLast.TabIndex = 12;
            this.BtnLast.Text = ">>";
            this.BtnLast.UseVisualStyleBackColor = true;
            this.BtnLast.Click += new System.EventHandler(this.BtnLast_Click);
            // 
            // BtnGo
            // 
            this.BtnGo.Location = new System.Drawing.Point(239, 21);
            this.BtnGo.Name = "BtnGo";
            this.BtnGo.Size = new System.Drawing.Size(37, 21);
            this.BtnGo.TabIndex = 14;
            this.BtnGo.Text = "Go";
            this.BtnGo.UseVisualStyleBackColor = true;
            this.BtnGo.Click += new System.EventHandler(this.BtnGo_Click);
            // 
            // TxtPageNo
            // 
            this.TxtPageNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPageNo.Location = new System.Drawing.Point(122, 21);
            this.TxtPageNo.MaxLength = 4;
            this.TxtPageNo.Name = "TxtPageNo";
            this.TxtPageNo.Size = new System.Drawing.Size(31, 21);
            this.TxtPageNo.TabIndex = 13;
            this.TxtPageNo.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.TxtPageNo.TextChanged += new System.EventHandler(this.TxtPageNo_TextChanged);
            this.TxtPageNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPageNo_KeyPress);
            this.TxtPageNo.Validated += new System.EventHandler(this.TxtPageNo_Validated);
            // 
            // lblPageDesc
            // 
            this.lblPageDesc.AutoSize = true;
            this.lblPageDesc.Location = new System.Drawing.Point(153, 6);
            this.lblPageDesc.Name = "lblPageDesc";
            this.lblPageDesc.Size = new System.Drawing.Size(0, 15);
            this.lblPageDesc.TabIndex = 14;
            // 
            // BtnShow
            // 
            this.BtnShow.BackColor = System.Drawing.Color.White;
            this.BtnShow.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShow.BackgroundImage")));
            this.BtnShow.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShow.ForeColor = System.Drawing.Color.White;
            this.BtnShow.Location = new System.Drawing.Point(599, 22);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(79, 30);
            this.BtnShow.TabIndex = 69;
            this.BtnShow.Text = "Show  &All";
            this.BtnShow.UseVisualStyleBackColor = false;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // TxtSPartNo
            // 
            this.TxtSPartNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPartNo.Location = new System.Drawing.Point(139, 46);
            this.TxtSPartNo.Name = "TxtSPartNo";
            this.TxtSPartNo.ReadOnly = true;
            this.TxtSPartNo.Size = new System.Drawing.Size(177, 21);
            this.TxtSPartNo.TabIndex = 16;
            this.TxtSPartNo.TextChanged += new System.EventHandler(this.TxtSPartNo_TextChanged);
            this.TxtSPartNo.DoubleClick += new System.EventHandler(this.TxtSPartNo_DoubleClick);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);
            this.TxtSPartNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSPartNo_KeyDown);
            this.TxtSPartNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSPartNo_KeyPress);
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(82, 49);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(54, 15);
            this.label7.TabIndex = 15;
            this.label7.Text = "Part No :";
            // 
            // FlexEditSch
            // 
            this.FlexEditSch.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexEditSch.AutoGenerateColumns = false;
            this.FlexEditSch.ColumnInfo = resources.GetString("FlexEditSch.ColumnInfo");
            this.FlexEditSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexEditSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlexEditSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlexEditSch.Location = new System.Drawing.Point(55, 79);
            this.FlexEditSch.Name = "FlexEditSch";
            this.FlexEditSch.Rows.Count = 2;
            this.FlexEditSch.Rows.DefaultSize = 20;
            this.FlexEditSch.Size = new System.Drawing.Size(804, 314);
            this.FlexEditSch.StyleInfo = resources.GetString("FlexEditSch.StyleInfo");
            this.FlexEditSch.TabIndex = 14;
            this.FlexEditSch.Tag = "";
            this.FlexEditSch.AfterSort += new C1.Win.C1FlexGrid.SortColEventHandler(this.FlexEditSch_AfterSort);
            this.FlexEditSch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexEditSch_MouseClick);
            // 
            // FrmTentativeSch
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(908, 509);
            this.Controls.Add(this.TbCtrlTensch);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmTentativeSch";
            this.Text = "Tentative Schedule";
            this.Activated += new System.EventHandler(this.FrmTentativeSch_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTentativeSch_FormClosing);
            this.Load += new System.EventHandler(this.FrmTentativeSch_Load);
            this.TbCtrlTensch.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTenSch)).EndInit();
            this.InnerPnl.ResumeLayout(false);
            this.GrpItemSelect.ResumeLayout(false);
            this.GrpItemSelect.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustItem)).EndInit();
            this.tabPage2.ResumeLayout(false);
            this.tabPage2.PerformLayout();
            this.groupBox6.ResumeLayout(false);
            this.groupBox6.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexEditSch)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlTensch;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.TextBox TxtScheduleNo;
        private System.Windows.Forms.TextBox SchYear;
        private System.Windows.Forms.TextBox TxtRemarks;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.TextBox TxtCustName;
        private System.Windows.Forms.TextBox TxtSchDate;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lbldate;
        private System.Windows.Forms.Label lbls2;
        private System.Windows.Forms.Label lbls5;
        private System.Windows.Forms.Label lbls4;
        private System.Windows.Forms.Label lbls3;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtSPartNo;
        private System.Windows.Forms.Label label7;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexEditSch;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.ComboBox CmbPageSize;
        private System.Windows.Forms.Label label22;
        private System.Windows.Forms.GroupBox groupBox6;
        private System.Windows.Forms.Label Page;
        private System.Windows.Forms.Button BtnPrevious;
        private System.Windows.Forms.Button BtnFirst;
        private System.Windows.Forms.Button BtnNext;
        private System.Windows.Forms.Button BtnLast;
        private System.Windows.Forms.Button BtnGo;
        private System.Windows.Forms.TextBox TxtPageNo;
        private System.Windows.Forms.Label lblPageDesc;
        private System.Windows.Forms.TextBox TxtIncMat;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblHelp1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdTenSch;
        private System.Windows.Forms.TextBox TxtSScheduleNo;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label9;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.Label label10;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label31;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.Panel InnerPnl;
        private System.Windows.Forms.GroupBox GrpItemSelect;
        private System.Windows.Forms.CheckBox ChkSelAll;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtSelItem;
        private System.Windows.Forms.Button BtnOk;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCustItem;
        private System.Windows.Forms.Button BtnItemSel;
    }
}