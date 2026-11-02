namespace SWOT_MFG
{
    partial class FrmMaintenanceSchNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMaintenanceSchNew));
            this.TbCtrlMainSch = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label3 = new System.Windows.Forms.Label();
            this.txtyear = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.DTPs = new System.Windows.Forms.DateTimePicker();
            this.CmbMainType = new System.Windows.Forms.ComboBox();
            this.LblS2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.LblHp = new System.Windows.Forms.Label();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.label18 = new System.Windows.Forms.Label();
            this.label31 = new System.Windows.Forms.Label();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtMainCategory = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.FlxMainSchedule = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.txtenqdate = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtAccYear = new System.Windows.Forms.TextBox();
            this.txtEntryNo = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.TxtDummyNo = new System.Windows.Forms.TextBox();
            this.LblSHelp2 = new System.Windows.Forms.Label();
            this.SFlxGrdMainSch = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtSEntry = new System.Windows.Forms.TextBox();
            this.BtnGet = new System.Windows.Forms.Button();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TbCtrlMainSch.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxMainSchedule)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMainSch)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlMainSch
            // 
            this.TbCtrlMainSch.Controls.Add(this.Add);
            this.TbCtrlMainSch.Controls.Add(this.Edit);
            this.TbCtrlMainSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbCtrlMainSch.Location = new System.Drawing.Point(1, 3);
            this.TbCtrlMainSch.Name = "TbCtrlMainSch";
            this.TbCtrlMainSch.SelectedIndex = 0;
            this.TbCtrlMainSch.Size = new System.Drawing.Size(1184, 554);
            this.TbCtrlMainSch.TabIndex = 32;
            this.TbCtrlMainSch.SelectedIndexChanged += new System.EventHandler(this.TbCtrlMainSch_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.txtyear);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.DTPs);
            this.Add.Controls.Add(this.CmbMainType);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.LblHp);
            this.Add.Controls.Add(this.TxtLocName);
            this.Add.Controls.Add(this.TxtLocCode);
            this.Add.Controls.Add(this.label18);
            this.Add.Controls.Add(this.label31);
            this.Add.Controls.Add(this.lblhelp1);
            this.Add.Controls.Add(this.label13);
            this.Add.Controls.Add(this.TxtMainCategory);
            this.Add.Controls.Add(this.label11);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.FlxMainSchedule);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.LblEntryNo);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.txtenqdate);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.txtAccYear);
            this.Add.Controls.Add(this.txtEntryNo);
            this.Add.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1176, 526);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(645, 96);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 392;
            this.label3.Text = "*";
            // 
            // txtyear
            // 
            this.txtyear.BackColor = System.Drawing.Color.White;
            this.txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtyear.Location = new System.Drawing.Point(539, 94);
            this.txtyear.Margin = new System.Windows.Forms.Padding(4);
            this.txtyear.MaxLength = 4;
            this.txtyear.Name = "txtyear";
            this.txtyear.Size = new System.Drawing.Size(103, 20);
            this.txtyear.TabIndex = 391;
            this.txtyear.Tag = "S Year";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(498, 93);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(38, 15);
            this.label6.TabIndex = 390;
            this.label6.Text = "Year :";
            // 
            // DTPs
            // 
            this.DTPs.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPs.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPs.Location = new System.Drawing.Point(713, 35);
            this.DTPs.Margin = new System.Windows.Forms.Padding(3, 5, 3, 5);
            this.DTPs.MaxDate = new System.DateTime(2018, 4, 1, 0, 0, 0, 0);
            this.DTPs.MinDate = new System.DateTime(2016, 12, 31, 0, 0, 0, 0);
            this.DTPs.Name = "DTPs";
            this.DTPs.Size = new System.Drawing.Size(17, 21);
            this.DTPs.TabIndex = 389;
            this.DTPs.Value = new System.DateTime(2017, 5, 16, 0, 0, 0, 0);
            this.DTPs.Visible = false;
            this.DTPs.ValueChanged += new System.EventHandler(this.DTPs_ValueChanged);
            // 
            // CmbMainType
            // 
            this.CmbMainType.BackColor = System.Drawing.Color.White;
            this.CmbMainType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMainType.FormattingEnabled = true;
            this.CmbMainType.Items.AddRange(new object[] {
            "Select",
            "General",
            "Predictive",
            "Preventive"});
            this.CmbMainType.Location = new System.Drawing.Point(201, 65);
            this.CmbMainType.Name = "CmbMainType";
            this.CmbMainType.Size = new System.Drawing.Size(134, 23);
            this.CmbMainType.TabIndex = 386;
            this.CmbMainType.Tag = "S Maintenance Type";
            // 
            // LblS2
            // 
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(187, 69);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(10, 11);
            this.LblS2.TabIndex = 388;
            this.LblS2.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(67, 67);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(117, 15);
            this.label1.TabIndex = 387;
            this.label1.Text = "Maintenance Type  :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(897, 82);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 385;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click_1);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(981, 39);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 384;
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(578, 16);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(58, 15);
            this.LblHp.TabIndex = 208;
            this.LblHp.Text = "Press F1 ";
            this.LblHp.Visible = false;
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocName.Location = new System.Drawing.Point(297, 13);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.ReadOnly = true;
            this.TxtLocName.Size = new System.Drawing.Size(279, 20);
            this.TxtLocName.TabIndex = 207;
            this.TxtLocName.TabStop = false;
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BackColor = System.Drawing.Color.White;
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocCode.Location = new System.Drawing.Point(204, 13);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.ReadOnly = true;
            this.TxtLocCode.Size = new System.Drawing.Size(94, 21);
            this.TxtLocCode.TabIndex = 0;
            this.TxtLocCode.Tag = "S Location";
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.Enter += new System.EventHandler(this.TxtLocCode_Enter);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            this.TxtLocCode.Leave += new System.EventHandler(this.TxtLocCode_Leave);
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label18.Location = new System.Drawing.Point(92, 15);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(92, 15);
            this.label18.TabIndex = 210;
            this.label18.Text = "Location Code :";
            // 
            // label31
            // 
            this.label31.AutoSize = true;
            this.label31.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label31.ForeColor = System.Drawing.Color.Blue;
            this.label31.Location = new System.Drawing.Point(189, 16);
            this.label31.Name = "label31";
            this.label31.Size = new System.Drawing.Size(12, 15);
            this.label31.TabIndex = 209;
            this.label31.Text = "*";
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(396, 86);
            this.lblhelp1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(55, 15);
            this.lblhelp1.TabIndex = 85;
            this.lblhelp1.Text = "Press F1";
            this.lblhelp1.Visible = false;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.ForeColor = System.Drawing.Color.Blue;
            this.label13.Location = new System.Drawing.Point(189, 94);
            this.label13.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(12, 15);
            this.label13.TabIndex = 84;
            this.label13.Text = "*";
            this.label13.Visible = false;
            // 
            // TxtMainCategory
            // 
            this.TxtMainCategory.BackColor = System.Drawing.Color.White;
            this.TxtMainCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMainCategory.Location = new System.Drawing.Point(203, 91);
            this.TxtMainCategory.Name = "TxtMainCategory";
            this.TxtMainCategory.Size = new System.Drawing.Size(189, 21);
            this.TxtMainCategory.TabIndex = 1;
            this.TxtMainCategory.Tag = "";
            this.TxtMainCategory.Visible = false;
            this.TxtMainCategory.TextChanged += new System.EventHandler(this.TxtMainCategory_TextChanged);
            this.TxtMainCategory.DoubleClick += new System.EventHandler(this.TxtMainCategory_DoubleClick);
            this.TxtMainCategory.Enter += new System.EventHandler(this.TxtMainCategory_Enter);
            this.TxtMainCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainCategory_KeyDown);
            this.TxtMainCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainCategory_KeyPress);
            this.TxtMainCategory.Leave += new System.EventHandler(this.TxtMainCategory_Leave);
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label11.Location = new System.Drawing.Point(11, 92);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(173, 15);
            this.label11.TabIndex = 81;
            this.label11.Text = "Maintenance Category Name :";
            this.label11.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(146, 114);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 77;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(372, 114);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 78;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // FlxMainSchedule
            // 
            this.FlxMainSchedule.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.FlxMainSchedule.ColumnInfo = resources.GetString("FlxMainSchedule.ColumnInfo");
            this.FlxMainSchedule.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxMainSchedule.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxMainSchedule.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxMainSchedule.Location = new System.Drawing.Point(10, 132);
            this.FlxMainSchedule.Name = "FlxMainSchedule";
            this.FlxMainSchedule.Rows.Count = 2;
            this.FlxMainSchedule.Rows.DefaultSize = 20;
            this.FlxMainSchedule.Size = new System.Drawing.Size(1157, 312);
            this.FlxMainSchedule.StyleInfo = resources.GetString("FlxMainSchedule.StyleInfo");
            this.FlxMainSchedule.TabIndex = 3;
            this.FlxMainSchedule.TabStop = false;
            this.FlxMainSchedule.Tag = "";
            this.FlxMainSchedule.LeaveCell += new System.EventHandler(this.FlxMainSchedule_LeaveCell);
            this.FlxMainSchedule.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxMainSchedule_AfterEdit);
            this.FlxMainSchedule.SetupEditor += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxMainSchedule_SetupEditor);
            this.FlxMainSchedule.Validated += new System.EventHandler(this.FlxMainSchedule_Validated);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(592, 475);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 30);
            this.BtnCancel.TabIndex = 5;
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
            this.BtnSubmit.Location = new System.Drawing.Point(509, 475);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(75, 30);
            this.BtnSubmit.TabIndex = 4;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(1033, 503);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(109, 15);
            this.label7.TabIndex = 33;
            this.label7.Text = "* Mandatory Fields";
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(100, 43);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(84, 15);
            this.LblEntryNo.TabIndex = 16;
            this.LblEntryNo.Text = "Schedule No :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(189, 43);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(12, 15);
            this.label5.TabIndex = 19;
            this.label5.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(883, 43);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(12, 15);
            this.label2.TabIndex = 27;
            this.label2.Text = "*";
            // 
            // txtenqdate
            // 
            this.txtenqdate.BackColor = System.Drawing.Color.White;
            this.txtenqdate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtenqdate.Enabled = false;
            this.txtenqdate.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtenqdate.Location = new System.Drawing.Point(897, 40);
            this.txtenqdate.Margin = new System.Windows.Forms.Padding(4);
            this.txtenqdate.Name = "txtenqdate";
            this.txtenqdate.ReadOnly = true;
            this.txtenqdate.Size = new System.Drawing.Size(103, 20);
            this.txtenqdate.TabIndex = 6;
            this.txtenqdate.TabStop = false;
            this.txtenqdate.Tag = "";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(790, 42);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(94, 15);
            this.label4.TabIndex = 24;
            this.label4.Text = "Schedule Date :";
            // 
            // txtAccYear
            // 
            this.txtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.txtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccYear.Enabled = false;
            this.txtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccYear.Location = new System.Drawing.Point(262, 40);
            this.txtAccYear.Margin = new System.Windows.Forms.Padding(4);
            this.txtAccYear.Name = "txtAccYear";
            this.txtAccYear.ReadOnly = true;
            this.txtAccYear.Size = new System.Drawing.Size(73, 20);
            this.txtAccYear.TabIndex = 5;
            this.txtAccYear.TabStop = false;
            this.txtAccYear.Tag = "";
            // 
            // txtEntryNo
            // 
            this.txtEntryNo.BackColor = System.Drawing.Color.LightGray;
            this.txtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtEntryNo.Enabled = false;
            this.txtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtEntryNo.Location = new System.Drawing.Point(203, 40);
            this.txtEntryNo.Margin = new System.Windows.Forms.Padding(4);
            this.txtEntryNo.MaxLength = 5;
            this.txtEntryNo.Name = "txtEntryNo";
            this.txtEntryNo.ReadOnly = true;
            this.txtEntryNo.Size = new System.Drawing.Size(60, 20);
            this.txtEntryNo.TabIndex = 4;
            this.txtEntryNo.TabStop = false;
            this.txtEntryNo.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Edit.Controls.Add(this.TxtDummyNo);
            this.Edit.Controls.Add(this.LblSHelp2);
            this.Edit.Controls.Add(this.SFlxGrdMainSch);
            this.Edit.Controls.Add(this.label8);
            this.Edit.Controls.Add(this.TxtSEntry);
            this.Edit.Controls.Add(this.BtnGet);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1176, 526);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // TxtDummyNo
            // 
            this.TxtDummyNo.Location = new System.Drawing.Point(907, 474);
            this.TxtDummyNo.Name = "TxtDummyNo";
            this.TxtDummyNo.Size = new System.Drawing.Size(100, 21);
            this.TxtDummyNo.TabIndex = 55;
            this.TxtDummyNo.Visible = false;
            // 
            // LblSHelp2
            // 
            this.LblSHelp2.AutoSize = true;
            this.LblSHelp2.BackColor = System.Drawing.Color.Transparent;
            this.LblSHelp2.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp2.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp2.Location = new System.Drawing.Point(242, 42);
            this.LblSHelp2.Name = "LblSHelp2";
            this.LblSHelp2.Size = new System.Drawing.Size(56, 15);
            this.LblSHelp2.TabIndex = 54;
            this.LblSHelp2.Text = "Press F1 ";
            this.LblSHelp2.Visible = false;
            // 
            // SFlxGrdMainSch
            // 
            this.SFlxGrdMainSch.AllowDelete = true;
            this.SFlxGrdMainSch.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.SFlxGrdMainSch.AllowEditing = false;
            this.SFlxGrdMainSch.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.SFlxGrdMainSch.ColumnInfo = resources.GetString("SFlxGrdMainSch.ColumnInfo");
            this.SFlxGrdMainSch.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.SFlxGrdMainSch.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMainSch.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.SFlxGrdMainSch.Location = new System.Drawing.Point(35, 73);
            this.SFlxGrdMainSch.Name = "SFlxGrdMainSch";
            this.SFlxGrdMainSch.Rows.Count = 2;
            this.SFlxGrdMainSch.Rows.DefaultSize = 20;
            this.SFlxGrdMainSch.Size = new System.Drawing.Size(1120, 395);
            this.SFlxGrdMainSch.StyleInfo = resources.GetString("SFlxGrdMainSch.StyleInfo");
            this.SFlxGrdMainSch.TabIndex = 50;
            this.SFlxGrdMainSch.TabStop = false;
            this.SFlxGrdMainSch.MouseClick += new System.Windows.Forms.MouseEventHandler(this.SFlxGrdMainSch_MouseClick);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(43, 42);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(84, 15);
            this.label8.TabIndex = 47;
            this.label8.Text = "Schedule No :";
            // 
            // TxtSEntry
            // 
            this.TxtSEntry.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEntry.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEntry.Location = new System.Drawing.Point(129, 39);
            this.TxtSEntry.MaxLength = 100;
            this.TxtSEntry.Name = "TxtSEntry";
            this.TxtSEntry.Size = new System.Drawing.Size(110, 21);
            this.TxtSEntry.TabIndex = 42;
            this.TxtSEntry.Tag = "";
            this.TxtSEntry.DoubleClick += new System.EventHandler(this.TxtSEntry_DoubleClick);
            this.TxtSEntry.Enter += new System.EventHandler(this.TxtSEntry_Enter);
            this.TxtSEntry.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEntry_KeyDown);
            this.TxtSEntry.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEntry_KeyPress);
            this.TxtSEntry.Leave += new System.EventHandler(this.TxtSEntry_Leave);
            // 
            // BtnGet
            // 
            this.BtnGet.BackColor = System.Drawing.Color.White;
            this.BtnGet.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnGet.BackgroundImage")));
            this.BtnGet.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnGet.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnGet.ForeColor = System.Drawing.Color.White;
            this.BtnGet.Location = new System.Drawing.Point(985, 34);
            this.BtnGet.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnGet.Name = "BtnGet";
            this.BtnGet.Size = new System.Drawing.Size(75, 30);
            this.BtnGet.TabIndex = 48;
            this.BtnGet.Text = "Get";
            this.BtnGet.UseVisualStyleBackColor = false;
            this.BtnGet.Click += new System.EventHandler(this.BtnGet_Click);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(1072, 34);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(75, 30);
            this.BtnShowAll.TabIndex = 49;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmMaintenanceSchNew
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1185, 558);
            this.Controls.Add(this.TbCtrlMainSch);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMaintenanceSchNew";
            this.Tag = "Maintenance ScheduleNew";
            this.Text = "Maintenance Planning";
            this.Load += new System.EventHandler(this.FrmMaintenanceSch_Load);
            this.TbCtrlMainSch.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxMainSchedule)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.SFlxGrdMainSch)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlMainSch;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSHelp2;
        private System.Windows.Forms.Button BtnGet;
        private C1.Win.C1FlexGrid.C1FlexGrid SFlxGrdMainSch;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtSEntry;
        private System.Windows.Forms.TextBox TxtDummyNo;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.Label label18;
        private System.Windows.Forms.Label label31;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtMainCategory;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label lblrow;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxMainSchedule;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox txtenqdate;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtAccYear;
        private System.Windows.Forms.TextBox txtEntryNo;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.ComboBox CmbMainType;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTPs;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtyear;
        private System.Windows.Forms.Label label6;

    }
}