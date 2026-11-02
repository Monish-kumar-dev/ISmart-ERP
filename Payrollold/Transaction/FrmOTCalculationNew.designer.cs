namespace SWOT_MFG
{
    partial class FrmOTCalculationNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOTCalculationNew));
            this.TblOT = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.TxtEntryDate = new System.Windows.Forms.TextBox();
            this.LblSerialDate = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblSerialNo = new System.Windows.Forms.Label();
            this.TxtEntryNo = new System.Windows.Forms.TextBox();
            this.button3 = new System.Windows.Forms.Button();
            this.dPkTodate = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.dpkFromDate = new System.Windows.Forms.DateTimePicker();
            this.LblAttendanceDate = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.lbls = new System.Windows.Forms.Label();
            this.lblF1 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLocation = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.Edit = new System.Windows.Forms.TabPage();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.TxtSToDate = new System.Windows.Forms.TextBox();
            this.TxtsFromDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.FlxSOTConfirmation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TblOT.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTConfirmation)).BeginInit();
            this.SuspendLayout();
            // 
            // TblOT
            // 
            this.TblOT.Controls.Add(this.Add);
            this.TblOT.Controls.Add(this.Edit);
            this.TblOT.Location = new System.Drawing.Point(2, 3);
            this.TblOT.Name = "TblOT";
            this.TblOT.SelectedIndex = 0;
            this.TblOT.Size = new System.Drawing.Size(1148, 493);
            this.TblOT.TabIndex = 206;
            this.TblOT.SelectedIndexChanged += new System.EventHandler(this.TblOT_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.Controls.Add(this.LblMonth);
            this.Add.Controls.Add(this.TxtYear);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Controls.Add(this.LblYear);
            this.Add.Controls.Add(this.LblS4);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.TxtEntryDate);
            this.Add.Controls.Add(this.LblSerialDate);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.LblSerialNo);
            this.Add.Controls.Add(this.TxtEntryNo);
            this.Add.Controls.Add(this.button3);
            this.Add.Controls.Add(this.dPkTodate);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtTo);
            this.Add.Controls.Add(this.dpkFromDate);
            this.Add.Controls.Add(this.LblAttendanceDate);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtFrom);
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
            this.Add.Size = new System.Drawing.Size(1140, 467);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(553, 10);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(48, 15);
            this.LblMonth.TabIndex = 235;
            this.LblMonth.Text = "Month :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(783, 7);
            this.TxtYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(76, 21);
            this.TxtYear.TabIndex = 234;
            this.TxtYear.Tag = "N Year";
            this.TxtYear.TextChanged += new System.EventHandler(this.TxtYear_TextChanged);
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            this.TxtYear.Validated += new System.EventHandler(this.TxtYear_Validated);
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(609, 7);
            this.CmbMonth.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(102, 23);
            this.CmbMonth.TabIndex = 233;
            this.CmbMonth.Tag = "S Month";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(740, 9);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(38, 15);
            this.LblYear.TabIndex = 236;
            this.LblYear.Text = "Year :";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(867, 10);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 238;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(717, 10);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 237;
            this.LblS3.Text = "*";
            // 
            // TxtEntryDate
            // 
            this.TxtEntryDate.AcceptsReturn = true;
            this.TxtEntryDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtEntryDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryDate.Enabled = false;
            this.TxtEntryDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryDate.Location = new System.Drawing.Point(609, 35);
            this.TxtEntryDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryDate.Name = "TxtEntryDate";
            this.TxtEntryDate.ReadOnly = true;
            this.TxtEntryDate.Size = new System.Drawing.Size(102, 21);
            this.TxtEntryDate.TabIndex = 232;
            this.TxtEntryDate.Tag = "";
            // 
            // LblSerialDate
            // 
            this.LblSerialDate.AutoSize = true;
            this.LblSerialDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSerialDate.Location = new System.Drawing.Point(529, 39);
            this.LblSerialDate.Name = "LblSerialDate";
            this.LblSerialDate.Size = new System.Drawing.Size(72, 15);
            this.LblSerialDate.TabIndex = 231;
            this.LblSerialDate.Text = "Entry Date  :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.Color.LightGray;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Enabled = false;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(230, 37);
            this.TxtAccYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(93, 21);
            this.TxtAccYear.TabIndex = 230;
            this.TxtAccYear.Tag = "S AccYear";
            // 
            // LblSerialNo
            // 
            this.LblSerialNo.AutoSize = true;
            this.LblSerialNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSerialNo.Location = new System.Drawing.Point(47, 41);
            this.LblSerialNo.Name = "LblSerialNo";
            this.LblSerialNo.Size = new System.Drawing.Size(62, 15);
            this.LblSerialNo.TabIndex = 228;
            this.LblSerialNo.Text = "Entry No  :";
            // 
            // TxtEntryNo
            // 
            this.TxtEntryNo.AcceptsReturn = true;
            this.TxtEntryNo.BackColor = System.Drawing.Color.LightGray;
            this.TxtEntryNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEntryNo.Enabled = false;
            this.TxtEntryNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEntryNo.Location = new System.Drawing.Point(114, 37);
            this.TxtEntryNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEntryNo.Name = "TxtEntryNo";
            this.TxtEntryNo.ReadOnly = true;
            this.TxtEntryNo.Size = new System.Drawing.Size(116, 21);
            this.TxtEntryNo.TabIndex = 229;
            this.TxtEntryNo.Tag = "S EntryNo";
            // 
            // button3
            // 
            this.button3.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button3.BackgroundImage")));
            this.button3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.ForeColor = System.Drawing.Color.White;
            this.button3.Location = new System.Drawing.Point(989, 45);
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
            this.dPkTodate.Location = new System.Drawing.Point(676, 64);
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
            this.label2.Location = new System.Drawing.Point(545, 66);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 223;
            this.label2.Text = "To Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(609, 64);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 226;
            this.TxtTo.Tag = "S Date";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtTo.Validated += new System.EventHandler(this.TxtToDate_Validated);
            // 
            // dpkFromDate
            // 
            this.dpkFromDate.CustomFormat = "dd/MMM/yyyy";
            this.dpkFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dpkFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dpkFromDate.Location = new System.Drawing.Point(183, 64);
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
            this.LblAttendanceDate.Location = new System.Drawing.Point(38, 66);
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
            this.LblS1.Location = new System.Drawing.Point(206, 68);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 220;
            this.LblS1.Text = "*";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(114, 64);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(87, 21);
            this.TxtFrom.TabIndex = 222;
            this.TxtFrom.Tag = "S Date";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFromDate_Validated);
            // 
            // lbls
            // 
            this.lbls.AutoSize = true;
            this.lbls.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbls.ForeColor = System.Drawing.Color.Blue;
            this.lbls.Location = new System.Drawing.Point(347, 12);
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
            this.lblF1.Location = new System.Drawing.Point(360, 13);
            this.lblF1.Name = "lblF1";
            this.lblF1.Size = new System.Drawing.Size(55, 15);
            this.lblF1.TabIndex = 212;
            this.lblF1.Text = "Press F1";
            this.lblF1.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Enabled = false;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(187, 9);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(153, 21);
            this.TxtLocationName.TabIndex = 209;
            this.TxtLocationName.Tag = "";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(114, 9);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 1;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // LblLocation
            // 
            this.LblLocation.AutoSize = true;
            this.LblLocation.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblLocation.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblLocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLocation.ForeColor = System.Drawing.Color.Black;
            this.LblLocation.Location = new System.Drawing.Point(49, 11);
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
            this.LblMandatory.Location = new System.Drawing.Point(809, 448);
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
            this.BtnCancel.Location = new System.Drawing.Point(570, 429);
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
            this.BtnSubmit.Location = new System.Drawing.Point(471, 429);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 205;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdSalaryProcess.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(7, 91);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.Count = 2;
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(1128, 332);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 5;
            this.FlxGrdSalaryProcess.Tag = "";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(882, 45);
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
            this.Edit.Controls.Add(this.label4);
            this.Edit.Controls.Add(this.label5);
            this.Edit.Controls.Add(this.textBox1);
            this.Edit.Controls.Add(this.TxtSLocationCode);
            this.Edit.Controls.Add(this.label6);
            this.Edit.Controls.Add(this.label3);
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
            this.Edit.Size = new System.Drawing.Size(1140, 467);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(294, 49);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(55, 15);
            this.label4.TabIndex = 230;
            this.label4.Text = "Press F1";
            this.label4.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(442, 18);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(55, 15);
            this.label5.TabIndex = 229;
            this.label5.Text = "Press F1";
            this.label5.Visible = false;
            // 
            // textBox1
            // 
            this.textBox1.AcceptsReturn = true;
            this.textBox1.BackColor = System.Drawing.Color.LightGray;
            this.textBox1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.textBox1.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.textBox1.Enabled = false;
            this.textBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBox1.ForeColor = System.Drawing.SystemColors.WindowText;
            this.textBox1.Location = new System.Drawing.Point(279, 13);
            this.textBox1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.textBox1.MaxLength = 100;
            this.textBox1.Name = "textBox1";
            this.textBox1.ReadOnly = true;
            this.textBox1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.textBox1.Size = new System.Drawing.Size(153, 21);
            this.textBox1.TabIndex = 226;
            this.textBox1.Tag = "";
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSLocationCode.Location = new System.Drawing.Point(206, 13);
            this.TxtSLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtSLocationCode.MaxLength = 100;
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.ReadOnly = true;
            this.TxtSLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtSLocationCode.TabIndex = 225;
            this.TxtSLocationCode.TabStop = false;
            this.TxtSLocationCode.Tag = "";
            this.TxtSLocationCode.DoubleClick += new System.EventHandler(this.TxtSLocationCode_DoubleClick);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);
            this.TxtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationCode_KeyDown);
            this.TxtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationCode_KeyPress);
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Cursor = System.Windows.Forms.Cursors.Default;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(141, 15);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label6.Size = new System.Drawing.Size(60, 15);
            this.label6.TabIndex = 227;
            this.label6.Text = "Location :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(365, 49);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(56, 15);
            this.label3.TabIndex = 224;
            this.label3.Text = "To Date :";
            // 
            // button2
            // 
            this.button2.BackColor = System.Drawing.Color.White;
            this.button2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button2.BackgroundImage")));
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.Color.White;
            this.button2.Location = new System.Drawing.Point(588, 13);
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
            this.TxtSToDate.BackColor = System.Drawing.Color.LightGray;
            this.TxtSToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSToDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSToDate.Enabled = false;
            this.TxtSToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSToDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSToDate.Location = new System.Drawing.Point(429, 47);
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
            this.TxtsFromDate.DoubleClick += new System.EventHandler(this.TxtsFromDate_DoubleClick);
            this.TxtsFromDate.Enter += new System.EventHandler(this.TxtsFromDate_Enter);
            this.TxtsFromDate.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsFromDate_KeyDown);
            this.TxtsFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsFromDate_KeyPress);
            this.TxtsFromDate.Leave += new System.EventHandler(this.TxtsFromDate_Leave);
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
            // FrmOTCalculationNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1152, 496);
            this.Controls.Add(this.TblOT);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOTCalculationNew";
            this.Text = "Over Time Calculation";
            this.Activated += new System.EventHandler(this.FrmOTCalculationNew_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmOTCalculationNew_FormClosing);
            this.Load += new System.EventHandler(this.FrmOTCalculationNew_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOTCalculationNew_KeyPress);
            this.TblOT.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTConfirmation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TblOT;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.DateTimePicker dPkTodate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.DateTimePicker dpkFromDate;
        private System.Windows.Forms.Label LblAttendanceDate;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label lbls;
        private System.Windows.Forms.Label lblF1;
        public System.Windows.Forms.TextBox TxtLocationName;
        public System.Windows.Forms.TextBox TxtLocationCode;
        public System.Windows.Forms.Label LblLocation;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalaryProcess;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button button2;
        public System.Windows.Forms.TextBox TxtSToDate;
        public System.Windows.Forms.TextBox TxtsFromDate;
        public System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOTConfirmation;
        private System.Windows.Forms.Button BtnShowAll;
        public System.Windows.Forms.TextBox TxtAccYear;
        public System.Windows.Forms.Label LblSerialNo;
        public System.Windows.Forms.TextBox TxtEntryNo;
        public System.Windows.Forms.TextBox TxtEntryDate;
        public System.Windows.Forms.Label LblSerialDate;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox textBox1;
        public System.Windows.Forms.TextBox TxtSLocationCode;
        public System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
    }
}