namespace SWOT_MFG
{
    partial class FrmOTCalculation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOTCalculation));
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TblOT = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.CheckWeekly = new System.Windows.Forms.CheckBox();
            this.button3 = new System.Windows.Forms.Button();
            this.dPkTodate = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.dpkFromDate = new System.Windows.Forms.DateTimePicker();
            this.LblAttendanceDate = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.lbls = new System.Windows.Forms.Label();
            this.lblF1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.button2 = new System.Windows.Forms.Button();
            this.TxtSToDate = new System.Windows.Forms.TextBox();
            this.TxtsFromDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.FlxSOTConfirmation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            this.TblOT.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTConfirmation)).BeginInit();
            this.SuspendLayout();
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdSalaryProcess.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(7, 68);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.Count = 2;
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(1128, 367);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 5;
            this.FlxGrdSalaryProcess.Tag = "";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdSalaryProcess.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalaryProcess_AfterEdit);
            this.FlxGrdSalaryProcess.LeaveEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalaryProcess_LeaveEdit);
            this.FlxGrdSalaryProcess.KeyPressEdit += new C1.Win.C1FlexGrid.KeyPressEditEventHandler(this.FlxGrdSalaryProcess_KeyPressEdit);
            // 
            // TblOT
            // 
            this.TblOT.Controls.Add(this.Add);
            this.TblOT.Controls.Add(this.Edit);
            this.TblOT.Location = new System.Drawing.Point(1, 3);
            this.TblOT.Name = "TblOT";
            this.TblOT.SelectedIndex = 0;
            this.TblOT.Size = new System.Drawing.Size(1148, 500);
            this.TblOT.TabIndex = 205;
            this.TblOT.SelectedIndexChanged += new System.EventHandler(this.TblOT_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.CheckWeekly);
            this.Add.Controls.Add(this.button3);
            this.Add.Controls.Add(this.dPkTodate);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.TxtToDate);
            this.Add.Controls.Add(this.dpkFromDate);
            this.Add.Controls.Add(this.LblAttendanceDate);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtFromDate);
            this.Add.Controls.Add(this.lbls);
            this.Add.Controls.Add(this.lblF1);
            this.Add.Controls.Add(this.TxtLocationName);
            this.Add.Controls.Add(this.TxtLocationCode);
            this.Add.Controls.Add(this.LblLocation);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.FlxGrdSalaryProcess);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1140, 474);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            this.Add.Click += new System.EventHandler(this.Add_Click);
            // 
            // CheckWeekly
            // 
            this.CheckWeekly.AutoSize = true;
            this.CheckWeekly.Location = new System.Drawing.Point(592, 43);
            this.CheckWeekly.Name = "CheckWeekly";
            this.CheckWeekly.Size = new System.Drawing.Size(62, 17);
            this.CheckWeekly.TabIndex = 228;
            this.CheckWeekly.Text = "Weekly";
            this.CheckWeekly.UseVisualStyleBackColor = true;
            // 
            // button3
            // 
            this.button3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button3.BackgroundImage")));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.White;
            this.button3.Location = new System.Drawing.Point(815, 22);
            this.button3.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(101, 30);
            this.button3.TabIndex = 227;
            this.button3.Text = "&Export Excel";
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // dPkTodate
            // 
            this.dPkTodate.CustomFormat = "dd/MMM/yyyy";
            this.dPkTodate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dPkTodate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dPkTodate.Location = new System.Drawing.Point(545, 41);
            this.dPkTodate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dPkTodate.Name = "dPkTodate";
            this.dPkTodate.Size = new System.Drawing.Size(19, 21);
            this.dPkTodate.TabIndex = 225;
            this.dPkTodate.ValueChanged += new System.EventHandler(this.dPkTodate_ValueChanged);
            this.dPkTodate.Validated += new System.EventHandler(this.dPkTodate_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(414, 43);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 223;
            this.label2.Text = "To Date :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(568, 45);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 224;
            this.label3.Text = "*";
            // 
            // TxtToDate
            // 
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(476, 41);
            this.TxtToDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.Size = new System.Drawing.Size(87, 21);
            this.TxtToDate.TabIndex = 226;
            this.TxtToDate.Tag = "S Date";
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // dpkFromDate
            // 
            this.dpkFromDate.CustomFormat = "dd/MMM/yyyy";
            this.dpkFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dpkFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dpkFromDate.Location = new System.Drawing.Point(357, 41);
            this.dpkFromDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dpkFromDate.Name = "dpkFromDate";
            this.dpkFromDate.Size = new System.Drawing.Size(19, 21);
            this.dpkFromDate.TabIndex = 221;
            this.dpkFromDate.ValueChanged += new System.EventHandler(this.dpkFromDate_ValueChanged);
            this.dpkFromDate.Validated += new System.EventHandler(this.dpkFromDate_Validated);
            // 
            // LblAttendanceDate
            // 
            this.LblAttendanceDate.AutoSize = true;
            this.LblAttendanceDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAttendanceDate.Location = new System.Drawing.Point(214, 43);
            this.LblAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblAttendanceDate.Name = "LblAttendanceDate";
            this.LblAttendanceDate.Size = new System.Drawing.Size(71, 15);
            this.LblAttendanceDate.TabIndex = 219;
            this.LblAttendanceDate.Text = "From Date :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(380, 45);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 220;
            this.LblS1.Text = "*";
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(288, 41);
            this.TxtFromDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.Size = new System.Drawing.Size(87, 21);
            this.TxtFromDate.TabIndex = 222;
            this.TxtFromDate.Tag = "S Date";
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Validated += new System.EventHandler(this.TxtFromDate_Validated);
            // 
            // lbls
            // 
            this.lbls.AutoSize = true;
            this.lbls.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls.ForeColor = System.Drawing.Color.Blue;
            this.lbls.Location = new System.Drawing.Point(522, 15);
            this.lbls.Name = "lbls";
            this.lbls.Size = new System.Drawing.Size(12, 15);
            this.lbls.TabIndex = 211;
            this.lbls.Text = "*";
            // 
            // lblF1
            // 
            this.lblF1.AutoSize = true;
            this.lblF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblF1.ForeColor = System.Drawing.Color.Blue;
            this.lblF1.Location = new System.Drawing.Point(535, 16);
            this.lblF1.Name = "lblF1";
            this.lblF1.Size = new System.Drawing.Size(105, 15);
            this.lblF1.TabIndex = 212;
            this.lblF1.Text = "Press F1 For Help";
            this.lblF1.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(362, 12);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(153, 21);
            this.TxtLocationName.TabIndex = 209;
            this.TxtLocationName.Tag = "S Location Name";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(289, 12);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location Code";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(225, 14);
            this.LblLocation.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblLocation.Name = "LblLocation";
            this.LblLocation.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblLocation.Size = new System.Drawing.Size(60, 15);
            this.LblLocation.TabIndex = 210;
            this.LblLocation.Text = "Location :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(809, 452);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(94, 13);
            this.LblMandatory.TabIndex = 207;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(627, 436);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 206;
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
            this.BtnSubmit.Location = new System.Drawing.Point(528, 436);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 205;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(708, 22);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(101, 30);
            this.BtnProcess.TabIndex = 4;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.checkBox1);
            this.Edit.Controls.Add(this.button2);
            this.Edit.Controls.Add(this.TxtSToDate);
            this.Edit.Controls.Add(this.TxtsFromDate);
            this.Edit.Controls.Add(this.label1);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.FlxSOTConfirmation);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1140, 474);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Location = new System.Drawing.Point(516, 51);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(62, 17);
            this.checkBox1.TabIndex = 229;
            this.checkBox1.Text = "Weekly";
            this.checkBox1.UseVisualStyleBackColor = true;
            this.checkBox1.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(387, 40);
            this.button2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(90, 34);
            this.button2.TabIndex = 214;
            this.button2.Text = "&Process";
            this.button2.UseVisualStyleBackColor = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // TxtSToDate
            // 
            this.TxtSToDate.AcceptsReturn = true;
            this.TxtSToDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSToDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSToDate.Enabled = false;
            this.TxtSToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSToDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSToDate.Location = new System.Drawing.Point(287, 47);
            this.TxtSToDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtSToDate.MaxLength = 100;
            this.TxtSToDate.Name = "TxtSToDate";
            this.TxtSToDate.ReadOnly = true;
            this.TxtSToDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSToDate.Size = new System.Drawing.Size(93, 21);
            this.TxtSToDate.TabIndex = 212;
            this.TxtSToDate.Tag = "";
            // 
            // TxtsFromDate
            // 
            this.TxtsFromDate.BackColor = System.Drawing.Color.White;
            this.TxtsFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsFromDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtsFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsFromDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtsFromDate.Location = new System.Drawing.Point(206, 47);
            this.TxtsFromDate.Margin = new System.Windows.Forms.Padding(4);
            this.TxtsFromDate.MaxLength = 100;
            this.TxtsFromDate.Name = "TxtsFromDate";
            this.TxtsFromDate.ReadOnly = true;
            this.TxtsFromDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtsFromDate.Size = new System.Drawing.Size(81, 21);
            this.TxtsFromDate.TabIndex = 211;
            this.TxtsFromDate.TabStop = false;
            this.TxtsFromDate.Tag = "";
            this.TxtsFromDate.TextChanged += new System.EventHandler(this.TxtsFromDate_TextChanged);
            this.TxtsFromDate.DoubleClick += new System.EventHandler(this.TxtsFromDate_DoubleClick);
            this.TxtsFromDate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsFromDate_KeyDown);
            this.TxtsFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsFromDate_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.White;
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(130, 49);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 213;
            this.label1.Text = "From Date :";
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(690, 47);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 34);
            this.button1.TabIndex = 100;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // FlxSOTConfirmation
            // 
            this.FlxSOTConfirmation.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSOTConfirmation.AllowEditing = false;
            this.FlxSOTConfirmation.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.FlxSOTConfirmation.ColumnInfo = resources.GetString("FlxSOTConfirmation.ColumnInfo");
            this.FlxSOTConfirmation.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxSOTConfirmation.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSOTConfirmation.IgnoreDiacritics = true;
            this.FlxSOTConfirmation.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSOTConfirmation.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSOTConfirmation.Location = new System.Drawing.Point(124, 83);
            this.FlxSOTConfirmation.Name = "FlxSOTConfirmation";
            this.FlxSOTConfirmation.Rows.Count = 2;
            this.FlxSOTConfirmation.Rows.DefaultSize = 19;
            this.FlxSOTConfirmation.Size = new System.Drawing.Size(775, 352);
            this.FlxSOTConfirmation.StyleInfo = resources.GetString("FlxSOTConfirmation.StyleInfo");
            this.FlxSOTConfirmation.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSOTConfirmation.TabIndex = 92;
            this.FlxSOTConfirmation.Tag = "";
            this.FlxSOTConfirmation.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSOTConfirmation_MouseClick);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(690, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 34);
            this.BtnShowAll.TabIndex = 97;
            this.BtnShowAll.Text = "&Show All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmOTCalculation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1150, 504);
            this.Controls.Add(this.TblOT);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOTCalculation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "OT Calculation";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOTConfirmation_FormClosing);
            this.Load += new System.EventHandler(this.FrmOTConfirmation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOTConfirmation_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).EndInit();
            this.TblOT.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTConfirmation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalaryProcess;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TabControl TblOT;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Label lbls;
        private System.Windows.Forms.Label lblF1;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Button BtnShowAll;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOTConfirmation;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.DateTimePicker dpkFromDate;
        private System.Windows.Forms.Label LblAttendanceDate;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.DateTimePicker dPkTodate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtToDate;
        public System.Windows.Forms.TextBox TxtSToDate;
        public System.Windows.Forms.TextBox TxtsFromDate;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.CheckBox CheckWeekly;
        private System.Windows.Forms.CheckBox checkBox1;
    }
}