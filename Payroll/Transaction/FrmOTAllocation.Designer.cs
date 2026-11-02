namespace SWOT_MFG
{
    partial class FrmOTAllocation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOTAllocation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TabControlOTAllocation = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.FlxGrdOTAllocationFrm = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.C1FromDt = new C1.Win.C1Input.C1DateEdit();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblTotalOTHrs = new System.Windows.Forms.Label();
            this.TxtAllotedHrs = new System.Windows.Forms.TextBox();
            this.lblrow = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.TxtEnd = new System.Windows.Forms.TextBox();
            this.LblEnd = new System.Windows.Forms.Label();
            this.TxtStart = new System.Windows.Forms.TextBox();
            this.LblStart = new System.Windows.Forms.Label();
            this.CobShift = new System.Windows.Forms.ComboBox();
            this.LblShift = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.CobDep = new System.Windows.Forms.ComboBox();
            this.LblDepart = new System.Windows.Forms.Label();
            this.CobZone = new System.Windows.Forms.ComboBox();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTDate = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdLoanCalculation = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EstimationHrs = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.InTime = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OutTime = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column8 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column6 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column7 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblZone = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSOTAllocation = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.button1 = new System.Windows.Forms.Button();
            this.LblSDate = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtSDate = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.GrdSOTAllocation = new SWOT_MFG.DataGridViewEx();
            this.Month = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Year = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TabControlOTAllocation.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdOTAllocationFrm)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.C1FromDt)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanCalculation)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTAllocation)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSOTAllocation)).BeginInit();
            this.SuspendLayout();
            // 
            // TabControlOTAllocation
            // 
            this.TabControlOTAllocation.Controls.Add(this.Add);
            this.TabControlOTAllocation.Controls.Add(this.Edit);
            this.TabControlOTAllocation.Location = new System.Drawing.Point(-4, -3);
            this.TabControlOTAllocation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TabControlOTAllocation.Name = "TabControlOTAllocation";
            this.TabControlOTAllocation.SelectedIndex = 0;
            this.TabControlOTAllocation.Size = new System.Drawing.Size(1226, 548);
            this.TabControlOTAllocation.TabIndex = 0;
            this.TabControlOTAllocation.SelectedIndexChanged += new System.EventHandler(this.TpLoanCalculation_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.FlxGrdOTAllocationFrm);
            this.Add.Controls.Add(this.C1FromDt);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.LblTotalOTHrs);
            this.Add.Controls.Add(this.TxtAllotedHrs);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.LblHp1);
            this.Add.Controls.Add(this.TxtEnd);
            this.Add.Controls.Add(this.LblEnd);
            this.Add.Controls.Add(this.TxtStart);
            this.Add.Controls.Add(this.LblStart);
            this.Add.Controls.Add(this.CobShift);
            this.Add.Controls.Add(this.LblShift);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CobDep);
            this.Add.Controls.Add(this.LblDepart);
            this.Add.Controls.Add(this.CobZone);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.TxtTDate);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdLoanCalculation);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblZone);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(1218, 520);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // FlxGrdOTAllocationFrm
            // 
            this.FlxGrdOTAllocationFrm.ColumnInfo = resources.GetString("FlxGrdOTAllocationFrm.ColumnInfo");
            this.FlxGrdOTAllocationFrm.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdOTAllocationFrm.Location = new System.Drawing.Point(1126, 28);
            this.FlxGrdOTAllocationFrm.Name = "FlxGrdOTAllocationFrm";
            this.FlxGrdOTAllocationFrm.Rows.Count = 2;
            this.FlxGrdOTAllocationFrm.Rows.DefaultSize = 20;
            this.FlxGrdOTAllocationFrm.Size = new System.Drawing.Size(21, 10);
            this.FlxGrdOTAllocationFrm.StyleInfo = resources.GetString("FlxGrdOTAllocationFrm.StyleInfo");
            this.FlxGrdOTAllocationFrm.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdOTAllocationFrm.TabIndex = 456;
            this.FlxGrdOTAllocationFrm.Tag = "";
            this.FlxGrdOTAllocationFrm.Visible = false;
            this.FlxGrdOTAllocationFrm.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            // 
            // C1FromDt
            // 
            this.C1FromDt.AutoOpen = false;
            this.C1FromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            // 
            // 
            // 
            this.C1FromDt.Calendar.DayNameLength = 1;
            this.C1FromDt.FormatType = C1.Win.C1Input.FormatTypeEnum.ShortDate;
            this.C1FromDt.ImagePadding = new System.Windows.Forms.Padding(0);
            this.C1FromDt.Location = new System.Drawing.Point(67, 17);
            this.C1FromDt.Name = "C1FromDt";
            this.C1FromDt.Size = new System.Drawing.Size(100, 19);
            this.C1FromDt.TabIndex = 435;
            this.C1FromDt.Tag = "D Date";
            this.C1FromDt.VisibleButtons = C1.Win.C1Input.DropDownControlButtonFlags.DropDown;
            this.C1FromDt.ValueChanged += new System.EventHandler(this.C1FromDt_ValueChanged);
            this.C1FromDt.TextChanged += new System.EventHandler(this.C1FromDt_TextChanged);
            this.C1FromDt.KeyDown += new System.Windows.Forms.KeyEventHandler(this.C1FromDt_KeyDown);
            this.C1FromDt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.C1FromDt_KeyPress);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(505, 21);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 74;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblTotalOTHrs
            // 
            this.LblTotalOTHrs.AutoSize = true;
            this.LblTotalOTHrs.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotalOTHrs.Location = new System.Drawing.Point(765, 478);
            this.LblTotalOTHrs.Name = "LblTotalOTHrs";
            this.LblTotalOTHrs.Size = new System.Drawing.Size(81, 15);
            this.LblTotalOTHrs.TabIndex = 102;
            this.LblTotalOTHrs.Text = "Total OT Hrs :";
            this.LblTotalOTHrs.Visible = false;
            // 
            // TxtAllotedHrs
            // 
            this.TxtAllotedHrs.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAllotedHrs.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAllotedHrs.Location = new System.Drawing.Point(861, 474);
            this.TxtAllotedHrs.Name = "TxtAllotedHrs";
            this.TxtAllotedHrs.Size = new System.Drawing.Size(96, 21);
            this.TxtAllotedHrs.TabIndex = 101;
            this.TxtAllotedHrs.Tag = "";
            this.TxtAllotedHrs.Visible = false;
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(826, 74);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(150, 18);
            this.lblrow.TabIndex = 100;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(432, 74);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(144, 18);
            this.LblRowInsert.TabIndex = 99;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(63, 70);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(113, 18);
            this.LblHp1.TabIndex = 98;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // TxtEnd
            // 
            this.TxtEnd.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEnd.Enabled = false;
            this.TxtEnd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEnd.Location = new System.Drawing.Point(812, 43);
            this.TxtEnd.Name = "TxtEnd";
            this.TxtEnd.Size = new System.Drawing.Size(141, 21);
            this.TxtEnd.TabIndex = 92;
            this.TxtEnd.Tag = "";
            this.TxtEnd.Visible = false;
            this.TxtEnd.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEnd_KeyDown);
            this.TxtEnd.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEnd_KeyPress);
            // 
            // LblEnd
            // 
            this.LblEnd.AutoSize = true;
            this.LblEnd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEnd.Location = new System.Drawing.Point(716, 45);
            this.LblEnd.Name = "LblEnd";
            this.LblEnd.Size = new System.Drawing.Size(93, 15);
            this.LblEnd.TabIndex = 91;
            this.LblEnd.Text = "Shift End Time :";
            this.LblEnd.Visible = false;
            // 
            // TxtStart
            // 
            this.TxtStart.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStart.Enabled = false;
            this.TxtStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStart.Location = new System.Drawing.Point(489, 41);
            this.TxtStart.Name = "TxtStart";
            this.TxtStart.Size = new System.Drawing.Size(141, 21);
            this.TxtStart.TabIndex = 90;
            this.TxtStart.Tag = "";
            this.TxtStart.Visible = false;
            this.TxtStart.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtStart_KeyDown);
            this.TxtStart.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStart_KeyPress);
            // 
            // LblStart
            // 
            this.LblStart.AutoSize = true;
            this.LblStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblStart.Location = new System.Drawing.Point(390, 43);
            this.LblStart.Name = "LblStart";
            this.LblStart.Size = new System.Drawing.Size(96, 15);
            this.LblStart.TabIndex = 89;
            this.LblStart.Text = "Shift Start Time :";
            this.LblStart.Visible = false;
            // 
            // CobShift
            // 
            this.CobShift.FormattingEnabled = true;
            this.CobShift.Location = new System.Drawing.Point(66, 40);
            this.CobShift.Name = "CobShift";
            this.CobShift.Size = new System.Drawing.Size(141, 23);
            this.CobShift.TabIndex = 87;
            this.CobShift.Visible = false;
            this.CobShift.TextChanged += new System.EventHandler(this.CobShift_TextChanged);
            this.CobShift.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CobShift_KeyDown);
            this.CobShift.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CobShift_KeyPress);
            // 
            // LblShift
            // 
            this.LblShift.AutoSize = true;
            this.LblShift.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblShift.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblShift.Location = new System.Drawing.Point(23, 44);
            this.LblShift.Name = "LblShift";
            this.LblShift.Size = new System.Drawing.Size(37, 15);
            this.LblShift.TabIndex = 86;
            this.LblShift.Text = "Shift :";
            this.LblShift.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(988, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 85;
            this.label1.Text = "*";
            // 
            // CobDep
            // 
            this.CobDep.FormattingEnabled = true;
            this.CobDep.Location = new System.Drawing.Point(812, 13);
            this.CobDep.Name = "CobDep";
            this.CobDep.Size = new System.Drawing.Size(172, 23);
            this.CobDep.TabIndex = 84;
            this.CobDep.Tag = "";
            this.CobDep.SelectedIndexChanged += new System.EventHandler(this.CobDep_SelectedIndexChanged);
            this.CobDep.TextChanged += new System.EventHandler(this.CobDep_TextChanged);
            this.CobDep.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CobDep_KeyDown);
            this.CobDep.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CobDep_KeyPress);
            // 
            // LblDepart
            // 
            this.LblDepart.AutoSize = true;
            this.LblDepart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDepart.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDepart.Location = new System.Drawing.Point(731, 17);
            this.LblDepart.Name = "LblDepart";
            this.LblDepart.Size = new System.Drawing.Size(78, 15);
            this.LblDepart.TabIndex = 83;
            this.LblDepart.Text = "Department :";
            // 
            // CobZone
            // 
            this.CobZone.FormattingEnabled = true;
            this.CobZone.Location = new System.Drawing.Point(489, 11);
            this.CobZone.Name = "CobZone";
            this.CobZone.Size = new System.Drawing.Size(141, 23);
            this.CobZone.TabIndex = 82;
            this.CobZone.Visible = false;
            this.CobZone.SelectedIndexChanged += new System.EventHandler(this.CobZone_SelectedIndexChanged);
            this.CobZone.TextChanged += new System.EventHandler(this.CobZone_TextChanged);
            this.CobZone.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CobZone_KeyDown);
            this.CobZone.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CobZone_KeyPress);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dateTimePicker1.Location = new System.Drawing.Point(371, 17);
            this.dateTimePicker1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 21);
            this.dateTimePicker1.TabIndex = 81;
            this.dateTimePicker1.Visible = false;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // TxtTDate
            // 
            this.TxtTDate.Enabled = false;
            this.TxtTDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTDate.Location = new System.Drawing.Point(289, 17);
            this.TxtTDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTDate.Name = "TxtTDate";
            this.TxtTDate.Size = new System.Drawing.Size(82, 21);
            this.TxtTDate.TabIndex = 80;
            this.TxtTDate.Tag = "";
            this.TxtTDate.Visible = false;
            this.TxtTDate.TextChanged += new System.EventHandler(this.TxtTDate_TextChanged);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.Location = new System.Drawing.Point(24, 16);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(39, 15);
            this.LblDate.TabIndex = 79;
            this.LblDate.Text = "Date :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(419, 479);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 76;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(921, 500);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 78;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(520, 479);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 77;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdLoanCalculation
            // 
            this.GrdLoanCalculation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLoanCalculation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLoanCalculation.ColumnHeadersHeight = 40;
            this.GrdLoanCalculation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLoanCalculation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode,
            this.EmployeeName,
            this.Column2,
            this.Column3,
            this.Column4,
            this.Column5,
            this.EstimationHrs,
            this.InTime,
            this.OutTime,
            this.Column8,
            this.Column6,
            this.Column7});
            this.GrdLoanCalculation.GridColor = System.Drawing.Color.Black;
            this.GrdLoanCalculation.Location = new System.Drawing.Point(26, 105);
            this.GrdLoanCalculation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLoanCalculation.Name = "GrdLoanCalculation";
            this.GrdLoanCalculation.RowHeadersWidth = 70;
            this.GrdLoanCalculation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLoanCalculation.Size = new System.Drawing.Size(1150, 344);
            this.GrdLoanCalculation.TabIndex = 75;
            this.GrdLoanCalculation.Tag = "SSSSOOOOOOOO";
            this.GrdLoanCalculation.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanCalculation_CellEnter);
            this.GrdLoanCalculation.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanCalculation_CellLeave);
            this.GrdLoanCalculation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanCalculation_RowsAdded);
            this.GrdLoanCalculation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLoanCalculation_RowsRemoved);
            this.GrdLoanCalculation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLoanCalculation_KeyDown);
            this.GrdLoanCalculation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdLoanCalculation_KeyPress);
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Width = 125;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "EmployeeName";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 200;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Shift Code";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Visible = false;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Shift Name";
            this.Column3.Name = "Column3";
            this.Column3.ReadOnly = true;
            // 
            // Column4
            // 
            this.Column4.HeaderText = "Start Time";
            this.Column4.Name = "Column4";
            this.Column4.ReadOnly = true;
            // 
            // Column5
            // 
            this.Column5.HeaderText = "End Time";
            this.Column5.Name = "Column5";
            this.Column5.ReadOnly = true;
            // 
            // EstimationHrs
            // 
            dataGridViewCellStyle2.Format = "F2";
            this.EstimationHrs.DefaultCellStyle = dataGridViewCellStyle2;
            this.EstimationHrs.HeaderText = "OT Estimate";
            this.EstimationHrs.Name = "EstimationHrs";
            this.EstimationHrs.ReadOnly = true;
            this.EstimationHrs.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.EstimationHrs.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // InTime
            // 
            this.InTime.HeaderText = "In Time";
            this.InTime.Name = "InTime";
            this.InTime.ReadOnly = true;
            this.InTime.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.InTime.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // OutTime
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.OutTime.DefaultCellStyle = dataGridViewCellStyle3;
            this.OutTime.HeaderText = "Out Time";
            this.OutTime.Name = "OutTime";
            this.OutTime.ReadOnly = true;
            this.OutTime.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.OutTime.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column8
            // 
            this.Column8.HeaderText = "Working Hours";
            this.Column8.Name = "Column8";
            this.Column8.ReadOnly = true;
            // 
            // Column6
            // 
            this.Column6.HeaderText = "Actual OT";
            this.Column6.Name = "Column6";
            this.Column6.ReadOnly = true;
            this.Column6.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column6.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column7
            // 
            this.Column7.HeaderText = "Alloted OT Hrs";
            this.Column7.Name = "Column7";
            this.Column7.ReadOnly = true;
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(633, 15);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 73;
            this.LblS2.Text = "*";
            this.LblS2.Visible = false;
            // 
            // LblZone
            // 
            this.LblZone.AutoSize = true;
            this.LblZone.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblZone.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblZone.Location = new System.Drawing.Point(445, 15);
            this.LblZone.Name = "LblZone";
            this.LblZone.Size = new System.Drawing.Size(41, 15);
            this.LblZone.TabIndex = 36;
            this.LblZone.Text = "Zone :";
            this.LblZone.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxSOTAllocation);
            this.Edit.Controls.Add(this.button1);
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.dateTimePicker2);
            this.Edit.Controls.Add(this.TxtSDate);
            this.Edit.Controls.Add(this.label2);
            this.Edit.Controls.Add(this.GrdSOTAllocation);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(1218, 520);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSOTAllocation
            // 
            this.FlxSOTAllocation.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSOTAllocation.AllowEditing = false;
            this.FlxSOTAllocation.AllowFiltering = true;
            this.FlxSOTAllocation.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxSOTAllocation.ColumnInfo = resources.GetString("FlxSOTAllocation.ColumnInfo");
            this.FlxSOTAllocation.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSOTAllocation.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSOTAllocation.IgnoreDiacritics = true;
            this.FlxSOTAllocation.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSOTAllocation.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSOTAllocation.Location = new System.Drawing.Point(97, 63);
            this.FlxSOTAllocation.Name = "FlxSOTAllocation";
            this.FlxSOTAllocation.Rows.Count = 2;
            this.FlxSOTAllocation.Rows.DefaultSize = 20;
            this.FlxSOTAllocation.Size = new System.Drawing.Size(777, 424);
            this.FlxSOTAllocation.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSOTAllocation.TabIndex = 94;
            this.FlxSOTAllocation.Tag = "";
            this.FlxSOTAllocation.TextChanged += new System.EventHandler(this.FlxSOTAllocation_TextChanged);
            this.FlxSOTAllocation.Click += new System.EventHandler(this.FlxSOTAllocation_Click);
            this.FlxSOTAllocation.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSOTAllocation_MouseClick);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(709, 12);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 34);
            this.button1.TabIndex = 86;
            this.button1.Text = "&Refresh";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(251, 16);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 85;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker2.Location = new System.Drawing.Point(227, 13);
            this.dateTimePicker2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(18, 21);
            this.dateTimePicker2.TabIndex = 84;
            this.dateTimePicker2.Visible = false;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // TxtSDate
            // 
            this.TxtSDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSDate.Location = new System.Drawing.Point(140, 13);
            this.TxtSDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSDate.Name = "TxtSDate";
            this.TxtSDate.Size = new System.Drawing.Size(105, 21);
            this.TxtSDate.TabIndex = 83;
            this.TxtSDate.Tag = "";
            this.TxtSDate.Visible = false;
            this.TxtSDate.TextChanged += new System.EventHandler(this.TxtSDate_TextChanged);
            this.TxtSDate.Enter += new System.EventHandler(this.TxtSDate_Enter);
            this.TxtSDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSDate_KeyPress);
            this.TxtSDate.Leave += new System.EventHandler(this.TxtSDate_Leave);
            this.TxtSDate.Validated += new System.EventHandler(this.TxtSDate_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(98, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(39, 15);
            this.label2.TabIndex = 82;
            this.label2.Text = "Date :";
            this.label2.Visible = false;
            // 
            // GrdSOTAllocation
            // 
            this.GrdSOTAllocation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSOTAllocation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.GrdSOTAllocation.ColumnHeadersHeight = 40;
            this.GrdSOTAllocation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSOTAllocation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Month,
            this.Year,
            this.Column1,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSOTAllocation.GridColor = System.Drawing.Color.Black;
            this.GrdSOTAllocation.Location = new System.Drawing.Point(97, 492);
            this.GrdSOTAllocation.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSOTAllocation.Name = "GrdSOTAllocation";
            this.GrdSOTAllocation.RowHeadersWidth = 70;
            this.GrdSOTAllocation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSOTAllocation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSOTAllocation.Size = new System.Drawing.Size(730, 10);
            this.GrdSOTAllocation.TabIndex = 40;
            this.GrdSOTAllocation.Visible = false;
            this.GrdSOTAllocation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSLoanCalculation_CellContentClick);
            this.GrdSOTAllocation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLoanCalculation_RowsAdded);
            this.GrdSOTAllocation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLoanCalculation_RowsRemoved);
            // 
            // Month
            // 
            this.Month.HeaderText = "Date";
            this.Month.Name = "Month";
            this.Month.ReadOnly = true;
            this.Month.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Month.Width = 150;
            // 
            // Year
            // 
            this.Year.HeaderText = "Zone";
            this.Year.Name = "Year";
            this.Year.ReadOnly = true;
            this.Year.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Year.Visible = false;
            this.Year.Width = 250;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Department";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 75;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 75;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(603, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 39;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmOTAllocation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1223, 549);
            this.Controls.Add(this.TabControlOTAllocation);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOTAllocation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "OT Allocation";
            this.Activated += new System.EventHandler(this.FrmLoanCalculation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanCalculation_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanCalculation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanCalculation_KeyPress);
            this.TabControlOTAllocation.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdOTAllocationFrm)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.C1FromDt)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanCalculation)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSOTAllocation)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSOTAllocation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TabControlOTAllocation;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblZone;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Button BtnProcess;
        private DataGridViewEx GrdLoanCalculation;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private DataGridViewEx GrdSOTAllocation;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtTDate;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.ComboBox CobDep;
        private System.Windows.Forms.Label LblDepart;
        private System.Windows.Forms.ComboBox CobZone;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblShift;
        private System.Windows.Forms.TextBox TxtStart;
        private System.Windows.Forms.Label LblStart;
        private System.Windows.Forms.TextBox TxtEnd;
        private System.Windows.Forms.Label LblEnd;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox TxtSDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.TextBox TxtAllotedHrs;
        private System.Windows.Forms.Label LblTotalOTHrs;
        private System.Windows.Forms.ComboBox CobShift;
        private System.Windows.Forms.Button button1;
        private C1.Win.C1Input.C1DateEdit C1FromDt;
        private System.Windows.Forms.DataGridViewTextBoxColumn Month;
        private System.Windows.Forms.DataGridViewTextBoxColumn Year;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column2;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column4;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column5;
        private System.Windows.Forms.DataGridViewTextBoxColumn EstimationHrs;
        private System.Windows.Forms.DataGridViewTextBoxColumn InTime;
        private System.Windows.Forms.DataGridViewTextBoxColumn OutTime;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column8;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column6;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column7;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdOTAllocationFrm;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSOTAllocation;
    }
}