namespace SWOT_MFG
{
    partial class FoodDeduction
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FoodDeduction));
            this.LblDate = new System.Windows.Forms.Label();
            this.dpkAttendanceDate = new System.Windows.Forms.DateTimePicker();
            this.LblAttendanceDate = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TblOT = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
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
            this.button1 = new System.Windows.Forms.Button();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.txtsDate = new System.Windows.Forms.TextBox();
            this.Date = new System.Windows.Forms.Label();
            this.FlxSOTConfirmation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnShowAll = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            this.TblOT.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTConfirmation)).BeginInit();
            this.SuspendLayout();
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(403, 41);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 42;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // dpkAttendanceDate
            // 
            this.dpkAttendanceDate.CustomFormat = "dd/MMM/yyyy";
            this.dpkAttendanceDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dpkAttendanceDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dpkAttendanceDate.Location = new System.Drawing.Point(365, 39);
            this.dpkAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dpkAttendanceDate.Name = "dpkAttendanceDate";
            this.dpkAttendanceDate.Size = new System.Drawing.Size(20, 21);
            this.dpkAttendanceDate.TabIndex = 40;
            this.dpkAttendanceDate.ValueChanged += new System.EventHandler(this.dpkAttendanceDate_ValueChanged);
            this.dpkAttendanceDate.Validating += new System.ComponentModel.CancelEventHandler(this.dpkAttendanceDate_Validating);
            // 
            // LblAttendanceDate
            // 
            this.LblAttendanceDate.AutoSize = true;
            this.LblAttendanceDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAttendanceDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblAttendanceDate.Location = new System.Drawing.Point(245, 41);
            this.LblAttendanceDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblAttendanceDate.Name = "LblAttendanceDate";
            this.LblAttendanceDate.Size = new System.Drawing.Size(39, 15);
            this.LblAttendanceDate.TabIndex = 38;
            this.LblAttendanceDate.Text = "Date :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(388, 42);
            this.LblS1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 39;
            this.LblS1.Text = "*";
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Location = new System.Drawing.Point(289, 39);
            this.TxtDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(94, 21);
            this.TxtDate.TabIndex = 41;
            this.TxtDate.Tag = "S Date";
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Columns;
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(5, 68);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.Count = 2;
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(914, 366);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 43;
            this.FlxGrdSalaryProcess.Tag = "SSSOOOOOO";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            this.FlxGrdSalaryProcess.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalaryProcess_AfterEdit);
            this.FlxGrdSalaryProcess.LeaveEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.FlxGrdSalaryProcess_LeaveEdit);
            // 
            // TblOT
            // 
            this.TblOT.Controls.Add(this.Add);
            this.TblOT.Controls.Add(this.Edit);
            this.TblOT.Location = new System.Drawing.Point(1, 3);
            this.TblOT.Name = "TblOT";
            this.TblOT.SelectedIndex = 0;
            this.TblOT.Size = new System.Drawing.Size(930, 500);
            this.TblOT.TabIndex = 205;
            this.TblOT.SelectedIndexChanged += new System.EventHandler(this.TblOT_SelectedIndexChanged);
            // 
            // Add
            // 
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
            this.Add.Controls.Add(this.dpkAttendanceDate);
            this.Add.Controls.Add(this.LblAttendanceDate);
            this.Add.Controls.Add(this.TxtDate);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(922, 474);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            this.Add.UseVisualStyleBackColor = true;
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
            this.TxtLocationCode.TabIndex = 208;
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
            this.LblLocation.Location = new System.Drawing.Point(227, 14);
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
            this.LblMandatory.Location = new System.Drawing.Point(819, 452);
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
            this.BtnCancel.Location = new System.Drawing.Point(461, 436);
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
            this.BtnSubmit.Location = new System.Drawing.Point(362, 436);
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
            this.BtnProcess.Location = new System.Drawing.Point(649, 19);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(101, 30);
            this.BtnProcess.TabIndex = 204;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // Edit
            // 
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.dateTimePicker1);
            this.Edit.Controls.Add(this.txtsDate);
            this.Edit.Controls.Add(this.Date);
            this.Edit.Controls.Add(this.FlxSOTConfirmation);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 22);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(922, 474);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            this.Edit.UseVisualStyleBackColor = true;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(413, 41);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(90, 34);
            this.button1.TabIndex = 100;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.CustomFormat = "dd/MMM/yyyy";
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dateTimePicker1.Location = new System.Drawing.Point(379, 46);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 98;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // txtsDate
            // 
            this.txtsDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtsDate.Enabled = false;
            this.txtsDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtsDate.Location = new System.Drawing.Point(303, 46);
            this.txtsDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtsDate.Name = "txtsDate";
            this.txtsDate.Size = new System.Drawing.Size(94, 21);
            this.txtsDate.TabIndex = 99;
            this.txtsDate.Tag = "";
            this.txtsDate.TextChanged += new System.EventHandler(this.txtsDate_TextChanged);
            // 
            // Date
            // 
            this.Date.AutoSize = true;
            this.Date.Location = new System.Drawing.Point(262, 50);
            this.Date.Name = "Date";
            this.Date.Size = new System.Drawing.Size(36, 13);
            this.Date.TabIndex = 93;
            this.Date.Text = "Date :";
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
            this.FlxSOTConfirmation.Size = new System.Drawing.Size(744, 352);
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
            this.BtnShowAll.Location = new System.Drawing.Point(685, 40);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(90, 34);
            this.BtnShowAll.TabIndex = 97;
            this.BtnShowAll.Text = "&Show All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FoodDeduction
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(931, 504);
            this.Controls.Add(this.TblOT);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FoodDeduction";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Tag = "Food Deduction";
            this.Text = "Food Deduction";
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

        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.DateTimePicker dpkAttendanceDate;
        private System.Windows.Forms.Label LblAttendanceDate;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.TextBox TxtDate;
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
        private System.Windows.Forms.Label Date;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOTConfirmation;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox txtsDate;
        private System.Windows.Forms.Button button1;
    }
}